# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import zipfile
from datetime import datetime, timedelta
from typing import Any

import gv_core_config as cfg

CARPETA_REPORTES_AUDITORIA = os.path.join(cfg.BASE_DIR, 'REPORTES', 'AUDITORIA_USUARIOS')


def _now_iso() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _blank_payload() -> dict[str, Any]:
    return {'_meta': {'next_id': 1}, 'items': []}


def _parse_dt(value: Any, *, end_of_day: bool = False) -> datetime | None:
    text = str(value or '').strip()
    if not text:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y'):
        try:
            dt = datetime.strptime(text, fmt)
            if fmt in ('%Y-%m-%d', '%d/%m/%Y') and end_of_day:
                return dt.replace(hour=23, minute=59, second=59)
            return dt
        except Exception:
            pass
    try:
        dt = datetime.fromisoformat(text)
        if end_of_day and dt.hour == 0 and dt.minute == 0 and dt.second == 0:
            return dt.replace(hour=23, minute=59, second=59)
        return dt
    except Exception:
        return None


def _normalize_event(item: dict[str, Any]) -> dict[str, Any]:
    raw = dict(item or {})
    fecha = str(raw.get('fecha') or _now_iso()).strip() or _now_iso()
    norm = {
        'id': int(raw.get('id') or 0),
        'fecha': fecha,
        'usuario_id': int(raw.get('usuario_id') or 0),
        'usuario': str(raw.get('usuario') or '').strip(),
        'nombre': str(raw.get('nombre') or '').strip(),
        'rol': str(raw.get('rol') or '').strip(),
        'accion': str(raw.get('accion') or '').strip().upper(),
        'modulo': str(raw.get('modulo') or '').strip().upper(),
        'detalle': str(raw.get('detalle') or '').strip(),
        'entidad': str(raw.get('entidad') or '').strip(),
        'entidad_id': int(raw.get('entidad_id') or 0),
        'resultado': str(raw.get('resultado') or 'OK').strip().upper() or 'OK',
        'extra': copy.deepcopy(raw.get('extra') or {}),
    }
    if not isinstance(norm['extra'], dict):
        norm['extra'] = {'valor': copy.deepcopy(norm['extra'])}
    if not norm['modulo']:
        norm['modulo'] = 'GENERAL'
    if not norm['accion']:
        norm['accion'] = 'ACCION'
    dt = _parse_dt(norm['fecha'])
    norm['_sort_ts'] = dt.timestamp() if dt else 0.0
    return norm


def ensure_auditoria_payload(payload: Any) -> dict[str, Any]:
    data = copy.deepcopy(payload) if isinstance(payload, dict) else _blank_payload()
    meta = data.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        data['_meta'] = meta
    meta['next_id'] = int(meta.get('next_id') or 1)
    items = data.get('items')
    if not isinstance(items, list):
        items = []
    clean: list[dict[str, Any]] = []
    seen_ids: set[int] = set()
    max_id = 0
    for raw in items:
        if not isinstance(raw, dict):
            continue
        item = _normalize_event(raw)
        if item['id'] <= 0 or item['id'] in seen_ids:
            continue
        seen_ids.add(item['id'])
        max_id = max(max_id, item['id'])
        clean.append(item)
    meta['next_id'] = max(int(meta.get('next_id') or 1), max_id + 1)
    clean.sort(key=lambda it: (float(it.get('_sort_ts') or 0.0), int(it.get('id') or 0)), reverse=True)
    for item in clean:
        item.pop('_sort_ts', None)
    data['items'] = clean
    return data


def registrar_evento(payload: Any, actor: dict[str, Any] | None, *, accion: str, modulo: str = 'GENERAL', detalle: str = '', entidad: str = '', entidad_id: int | None = None, resultado: str = 'OK', extra: dict[str, Any] | None = None, fecha: str | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_auditoria_payload(payload)
    actor = dict(actor or {})
    new_id = int(data.setdefault('_meta', {}).get('next_id') or 1)
    data['_meta']['next_id'] = new_id + 1
    item = _normalize_event({
        'id': new_id,
        'fecha': str(fecha or _now_iso()),
        'usuario_id': int(actor.get('id') or 0),
        'usuario': str(actor.get('usuario') or '').strip(),
        'nombre': str(actor.get('nombre') or '').strip(),
        'rol': str(actor.get('rol') or '').strip(),
        'accion': accion,
        'modulo': modulo,
        'detalle': detalle,
        'entidad': entidad,
        'entidad_id': int(entidad_id or 0),
        'resultado': resultado,
        'extra': copy.deepcopy(extra or {}),
    })
    item.pop('_sort_ts', None)
    items = list(data.get('items') or [])
    items.insert(0, item)
    data['items'] = items
    return ensure_auditoria_payload(data), copy.deepcopy(item)


def filtrar_eventos(payload: Any, *, usuario: str = '', accion: str = '', modulo: str = '', resultado: str = '', fecha_desde: str = '', fecha_hasta: str = '', texto: str = '', limit: int | None = None) -> list[dict[str, Any]]:
    data = ensure_auditoria_payload(payload)
    usuario = str(usuario or '').strip().lower()
    accion = str(accion or '').strip().upper()
    modulo = str(modulo or '').strip().upper()
    resultado = str(resultado or '').strip().upper()
    texto = str(texto or '').strip().lower()
    desde_dt = _parse_dt(fecha_desde)
    hasta_dt = _parse_dt(fecha_hasta, end_of_day=True)
    out: list[dict[str, Any]] = []
    for raw in data.get('items') or []:
        item = _normalize_event(raw)
        if usuario:
            blob_user = ' '.join([str(item.get('usuario') or ''), str(item.get('nombre') or ''), str(item.get('rol') or '')]).lower()
            if usuario not in blob_user:
                continue
        if accion and str(item.get('accion') or '').upper() != accion:
            continue
        if modulo and str(item.get('modulo') or '').upper() != modulo:
            continue
        if resultado and str(item.get('resultado') or '').upper() != resultado:
            continue
        item_dt = _parse_dt(item.get('fecha'))
        if desde_dt and (item_dt is None or item_dt < desde_dt):
            continue
        if hasta_dt and (item_dt is None or item_dt > hasta_dt):
            continue
        if texto:
            blob = ' '.join([
                str(item.get('usuario') or ''),
                str(item.get('nombre') or ''),
                str(item.get('rol') or ''),
                str(item.get('accion') or ''),
                str(item.get('modulo') or ''),
                str(item.get('detalle') or ''),
                str(item.get('entidad') or ''),
                json.dumps(item.get('extra') or {}, ensure_ascii=False),
            ]).lower()
            if texto not in blob:
                continue
        item.pop('_sort_ts', None)
        out.append(item)
        if limit and len(out) >= int(limit):
            break
    return out


def resumen_eventos(rows: list[dict[str, Any]]) -> dict[str, Any]:
    total = len(rows or [])
    by_user: dict[str, int] = {}
    by_action: dict[str, int] = {}
    by_module: dict[str, int] = {}
    by_result: dict[str, int] = {}
    for item in rows or []:
        user = str(item.get('usuario') or item.get('nombre') or '(sin usuario)').strip() or '(sin usuario)'
        by_user[user] = by_user.get(user, 0) + 1
        action = str(item.get('accion') or '(sin acción)').strip() or '(sin acción)'
        by_action[action] = by_action.get(action, 0) + 1
        module = str(item.get('modulo') or '(sin módulo)').strip() or '(sin módulo)'
        by_module[module] = by_module.get(module, 0) + 1
        result = str(item.get('resultado') or '(sin resultado)').strip() or '(sin resultado)'
        by_result[result] = by_result.get(result, 0) + 1
    return {
        'total': total,
        'usuarios': len(by_user),
        'acciones': len(by_action),
        'modulos': len(by_module),
        'resultados': len(by_result),
        'por_usuario': sorted(by_user.items(), key=lambda it: (-it[1], str(it[0]).lower())),
        'por_accion': sorted(by_action.items(), key=lambda it: (-it[1], str(it[0]).lower())),
        'por_modulo': sorted(by_module.items(), key=lambda it: (-it[1], str(it[0]).lower())),
        'por_resultado': sorted(by_result.items(), key=lambda it: (-it[1], str(it[0]).lower())),
        'primero': (rows[-1] if rows else None),
        'ultimo': (rows[0] if rows else None),
    }


def exportar_reporte_auditoria(payload: Any, *, filtros: dict[str, Any] | None = None, output_dir: str | None = None) -> dict[str, Any]:
    filtros = dict(filtros or {})
    rows = filtrar_eventos(
        payload,
        usuario=filtros.get('usuario', ''),
        accion=filtros.get('accion', ''),
        modulo=filtros.get('modulo', ''),
        resultado=filtros.get('resultado', ''),
        fecha_desde=filtros.get('fecha_desde', ''),
        fecha_hasta=filtros.get('fecha_hasta', ''),
        texto=filtros.get('texto', ''),
    )
    resumen = resumen_eventos(rows)
    out_dir = output_dir or CARPETA_REPORTES_AUDITORIA
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base = os.path.join(out_dir, f'AUDITORIA_USUARIOS_{stamp}')
    json_path = base + '.json'
    txt_path = base + '.txt'
    zip_path = base + '.zip'
    payload_json = {
        'generated_at': _now_iso(),
        'filters': filtros,
        'summary': resumen,
        'items': rows,
    }
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(payload_json, fh, ensure_ascii=False, indent=2)
    lines = [
        'AUDITORÍA POR USUARIO',
        f"Generado: {_now_iso()}",
        '',
        'FILTROS',
        f"- Usuario: {filtros.get('usuario', '') or 'Todos'}",
        f"- Acción: {filtros.get('accion', '') or 'Todas'}",
        f"- Módulo: {filtros.get('modulo', '') or 'Todos'}",
        f"- Resultado: {filtros.get('resultado', '') or 'Todos'}",
        f"- Desde: {filtros.get('fecha_desde', '') or '-'}",
        f"- Hasta: {filtros.get('fecha_hasta', '') or '-'}",
        f"- Texto: {filtros.get('texto', '') or '-'}",
        '',
        'RESUMEN',
        f"- Registros: {resumen.get('total', 0)}",
        f"- Usuarios: {resumen.get('usuarios', 0)}",
        f"- Acciones: {resumen.get('acciones', 0)}",
        f"- Módulos: {resumen.get('modulos', 0)}",
        f"- Resultados: {resumen.get('resultados', 0)}",
        '',
        'TOP USUARIOS',
    ]
    for name, count in (resumen.get('por_usuario') or [])[:10]:
        lines.append(f'- {name}: {count}')
    lines.extend(['', 'TOP ACCIONES'])
    for name, count in (resumen.get('por_accion') or [])[:10]:
        lines.append(f'- {name}: {count}')
    lines.extend(['', 'TOP RESULTADOS'])
    for name, count in (resumen.get('por_resultado') or [])[:10]:
        lines.append(f'- {name}: {count}')
    lines.extend(['', 'REGISTROS'])
    for item in rows:
        lines.extend([
            f"[{item.get('fecha', '')}] {item.get('usuario', '') or '(sin usuario)'} | {item.get('rol', '') or '-'} | {item.get('modulo', '')} | {item.get('accion', '')} | {item.get('resultado', '')}",
            str(item.get('detalle') or '-'),
            '',
        ])
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(lines).strip() + '\n')
    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(json_path, arcname=os.path.basename(json_path))
        zf.write(txt_path, arcname=os.path.basename(txt_path))
    return {
        'output_dir': out_dir,
        'json_path': json_path,
        'txt_path': txt_path,
        'zip_path': zip_path,
        'summary': resumen,
        'count': len(rows),
    }
