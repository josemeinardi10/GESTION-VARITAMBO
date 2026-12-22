# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import shutil
import zipfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg
from gv_data_backend import DataBackend
from gv_data_repositories import build_default_file_map

CARPETA_REPORTES_ESCALABILIDAD = os.path.join(cfg.BASE_DIR, 'REPORTES', 'ESCALABILIDAD')

DEFAULT_POLICY = {
    'umbral_mb_alerta_coleccion': 25,
    'umbral_registros_alerta_coleccion': 20000,
    'umbral_mb_total_postgres': 150,
    'umbral_registros_total_postgres': 120000,
    'max_filas_ui_sugerido': 5000,
    'limpieza_temporales_habilitada': True,
}


def _now_iso() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _blank_payload() -> dict[str, Any]:
    return {
        '_meta': {'version': 1, 'updated_at': _now_iso()},
        'policy': copy.deepcopy(DEFAULT_POLICY),
    }


def ensure_scalability_payload(payload: Any) -> dict[str, Any]:
    data = copy.deepcopy(payload) if isinstance(payload, dict) else _blank_payload()
    meta = data.get('_meta')
    if not isinstance(meta, dict):
        meta = {}
    meta['version'] = int(meta.get('version') or 1)
    meta['updated_at'] = str(meta.get('updated_at') or _now_iso())
    data['_meta'] = meta
    pol = data.get('policy')
    if not isinstance(pol, dict):
        pol = {}
    clean = copy.deepcopy(DEFAULT_POLICY)
    clean['umbral_mb_alerta_coleccion'] = max(1, int(pol.get('umbral_mb_alerta_coleccion') or DEFAULT_POLICY['umbral_mb_alerta_coleccion']))
    clean['umbral_registros_alerta_coleccion'] = max(1, int(pol.get('umbral_registros_alerta_coleccion') or DEFAULT_POLICY['umbral_registros_alerta_coleccion']))
    clean['umbral_mb_total_postgres'] = max(10, int(pol.get('umbral_mb_total_postgres') or DEFAULT_POLICY['umbral_mb_total_postgres']))
    clean['umbral_registros_total_postgres'] = max(1000, int(pol.get('umbral_registros_total_postgres') or DEFAULT_POLICY['umbral_registros_total_postgres']))
    clean['max_filas_ui_sugerido'] = max(100, int(pol.get('max_filas_ui_sugerido') or DEFAULT_POLICY['max_filas_ui_sugerido']))
    clean['limpieza_temporales_habilitada'] = bool(pol.get('limpieza_temporales_habilitada', DEFAULT_POLICY['limpieza_temporales_habilitada']))
    data['policy'] = clean
    return data


def set_policy(payload: Any, **kwargs) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_scalability_payload(payload)
    pol = dict(data.get('policy') or {})
    for key in DEFAULT_POLICY:
        if key in kwargs and kwargs[key] is not None:
            pol[key] = kwargs[key]
    data = ensure_scalability_payload({'_meta': data.get('_meta', {}), 'policy': pol})
    data['_meta']['updated_at'] = _now_iso()
    return data, copy.deepcopy(data['policy'])


def _safe_int(value: Any) -> int:
    try:
        return int(value or 0)
    except Exception:
        return 0


def _safe_size(path: str) -> int:
    try:
        return os.path.getsize(path) if path and os.path.exists(path) and os.path.isfile(path) else 0
    except Exception:
        return 0


def _fmt_dt(path: str) -> str:
    try:
        if path and os.path.exists(path):
            return datetime.fromtimestamp(os.path.getmtime(path)).strftime('%Y-%m-%d %H:%M:%S')
    except Exception:
        pass
    return ''


def _bytes_to_mb(value: int | float) -> float:
    return round(float(value or 0) / (1024.0 * 1024.0), 2)


def _dir_stats(path: str) -> dict[str, Any]:
    info = {'path': path, 'files': 0, 'size_bytes': 0, 'size_mb': 0.0}
    if not path or not os.path.exists(path):
        return info
    for root, _dirs, files in os.walk(path):
        for name in files:
            full = os.path.join(root, name)
            info['files'] += 1
            info['size_bytes'] += _safe_size(full)
    info['size_mb'] = _bytes_to_mb(info['size_bytes'])
    return info


def _temp_dirs(base_dir: str | None = None) -> list[dict[str, str]]:
    bdir = base_dir or cfg.BASE_DIR
    return [
        {'nombre': 'REPORTES', 'path': os.path.join(bdir, 'REPORTES')},
        {'nombre': 'ERRORES', 'path': os.path.join(bdir, 'ERRORES')},
        {'nombre': 'ACTUALIZACIONES', 'path': os.path.join(bdir, 'ACTUALIZACIONES')},
        {'nombre': 'BACKUPS', 'path': os.path.join(bdir, 'BACKUPS')},
        {'nombre': 'TMP', 'path': os.path.join(bdir, 'TMP')},
        {'nombre': 'TEMP', 'path': os.path.join(bdir, 'TEMP')},
        {'nombre': 'REPORTES/TMP', 'path': os.path.join(bdir, 'REPORTES', 'TMP')},
        {'nombre': '__pycache__', 'path': os.path.join(bdir, '__pycache__')},
    ]


def _recommendations(rows: list[dict[str, Any]], summary: dict[str, Any], policy: dict[str, Any], backend_status: dict[str, Any], dir_rows: list[dict[str, Any]]) -> list[str]:
    recs: list[str] = []
    mode = str((backend_status or {}).get('mode') or 'local_json')
    if mode == 'local_json' and (summary.get('total_size_mb', 0.0) >= float(policy.get('umbral_mb_total_postgres', 0)) or summary.get('total_registros', 0) >= int(policy.get('umbral_registros_total_postgres', 0))):
        recs.append('El volumen total del backend ya es alto para JSON local. Conviene evaluar PostgreSQL como backend activo.')
    hot_rows = [r for r in rows if bool(r.get('hotspot'))]
    if hot_rows:
        top = ', '.join(str(r.get('coleccion') or '') for r in hot_rows[:5])
        recs.append(f'Hay colecciones con crecimiento sensible: {top}. Conviene revisar archivado, filtros y uso de reportes por período.')
    very_large = [r for r in rows if int(r.get('registros') or 0) >= int(policy.get('max_filas_ui_sugerido') or 0)]
    if very_large:
        top = ', '.join(str(r.get('coleccion') or '') for r in very_large[:5])
        recs.append(f'Algunas colecciones superan el tamaño sugerido para grillas directas ({policy.get("max_filas_ui_sugerido")} filas): {top}.')
    reportes_row = next((r for r in dir_rows if str(r.get('directorio') or '') == 'REPORTES'), None)
    if reportes_row and float(reportes_row.get('size_mb') or 0) >= 150:
        recs.append('La carpeta REPORTES ya acumuló bastante espacio. Conviene depurar reportes viejos o moverlos fuera de la carpeta principal.')
    errores_row = next((r for r in dir_rows if str(r.get('directorio') or '') == 'ERRORES'), None)
    if errores_row and int(errores_row.get('archivos') or 0) >= 50:
        recs.append('Hay muchas trazas en ERRORES. Conviene revisarlas y limpiar las que ya no sean útiles.')
    if not recs:
        recs.append('Escala operativa saludable: no se detectan umbrales críticos con la política actual.')
    return recs


def _backend_status_from_app(app: Any = None, *, base_dir: str | None = None) -> dict[str, Any]:
    if app is not None:
        backend = getattr(app, 'data_backend', None)
        if backend is not None:
            try:
                return backend.status()
            except Exception:
                pass
    try:
        backend = DataBackend()
        return backend.status()
    except Exception:
        return {'mode': 'local_json', 'configured_mode': 'local_json', 'runtime_error': '', 'collections': {}}


def build_snapshot(payload: Any, *, app: Any = None, backend_status: dict[str, Any] | None = None, current_user: dict[str, Any] | None = None, base_dir: str | None = None) -> dict[str, Any]:
    data = ensure_scalability_payload(payload)
    pol = copy.deepcopy(data.get('policy') or DEFAULT_POLICY)
    bdir = base_dir or cfg.BASE_DIR
    status = backend_status if isinstance(backend_status, dict) else _backend_status_from_app(app, base_dir=bdir)
    file_map = build_default_file_map()
    collections = dict((status.get('collections') or {}))
    rows: list[dict[str, Any]] = []
    total_bytes = 0
    total_registros = 0
    names = sorted(set(file_map.keys()) | set(collections.keys()))
    for name in names:
        info = collections.get(name) or {}
        path = str(info.get('path') or file_map.get(name) or '')
        registros = _safe_int(info.get('count'))
        size_bytes = _safe_size(path)
        total_bytes += size_bytes
        total_registros += registros
        size_mb = _bytes_to_mb(size_bytes)
        hotspot = bool(size_mb >= float(pol.get('umbral_mb_alerta_coleccion') or 0) or registros >= int(pol.get('umbral_registros_alerta_coleccion') or 0))
        promedio = round((size_bytes / registros), 2) if registros > 0 else 0.0
        rows.append({
            'coleccion': name,
            'modo': str(info.get('mode') or status.get('mode') or ''),
            'path': path,
            'registros': registros,
            'size_bytes': size_bytes,
            'size_mb': size_mb,
            'promedio_bytes_por_registro': promedio,
            'modificado': _fmt_dt(path),
            'hotspot': hotspot,
            'alerta': 'Sí' if hotspot else '',
        })
    rows.sort(key=lambda item: (float(item.get('size_mb') or 0), int(item.get('registros') or 0)), reverse=True)
    dir_rows: list[dict[str, Any]] = []
    for item in _temp_dirs(bdir):
        stats = _dir_stats(item['path'])
        dir_rows.append({
            'directorio': item['nombre'],
            'path': item['path'],
            'archivos': int(stats.get('files') or 0),
            'size_bytes': int(stats.get('size_bytes') or 0),
            'size_mb': float(stats.get('size_mb') or 0.0),
        })
    dir_rows.sort(key=lambda item: float(item.get('size_mb') or 0), reverse=True)
    summary = {
        'colecciones_total': len(rows),
        'colecciones_con_alerta': sum(1 for r in rows if bool(r.get('hotspot'))),
        'total_registros': total_registros,
        'total_size_bytes': total_bytes,
        'total_size_mb': _bytes_to_mb(total_bytes),
        'coleccion_mayor': (rows[0].get('coleccion') if rows else ''),
        'coleccion_mayor_mb': (rows[0].get('size_mb') if rows else 0.0),
    }
    recs = _recommendations(rows, summary, pol, status, dir_rows)
    return {
        'generated_at': _now_iso(),
        'policy': pol,
        'backend_status': {
            'mode': str(status.get('mode') or ''),
            'configured_mode': str(status.get('configured_mode') or ''),
            'runtime_error': str(status.get('runtime_error') or ''),
        },
        'current_user': copy.deepcopy(current_user or {}),
        'summary': summary,
        'rows': rows,
        'directories': dir_rows,
        'recommendations': recs,
    }


def exportar_reporte_escalabilidad(payload: Any, *, app: Any = None, backend_status: dict[str, Any] | None = None, current_user: dict[str, Any] | None = None, output_dir: str | None = None, base_dir: str | None = None) -> dict[str, Any]:
    snapshot = build_snapshot(payload, app=app, backend_status=backend_status, current_user=current_user, base_dir=base_dir)
    out_dir = output_dir or CARPETA_REPORTES_ESCALABILIDAD
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base_name = os.path.join(out_dir, f'ESCALABILIDAD_{stamp}')
    json_path = base_name + '.json'
    txt_path = base_name + '.txt'
    zip_path = base_name + '.zip'
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(snapshot, fh, ensure_ascii=False, indent=2)
    lines = [
        'ESCALABILIDAD',
        f"Generado: {snapshot.get('generated_at', '')}",
        f"Modo backend: {snapshot.get('backend_status', {}).get('mode', '')}",
        '',
        'RESUMEN',
        f"- Colecciones: {snapshot.get('summary', {}).get('colecciones_total', 0)}",
        f"- Colecciones con alerta: {snapshot.get('summary', {}).get('colecciones_con_alerta', 0)}",
        f"- Registros totales: {snapshot.get('summary', {}).get('total_registros', 0)}",
        f"- Tamaño total aprox.: {snapshot.get('summary', {}).get('total_size_mb', 0.0)} MB",
        f"- Colección mayor: {snapshot.get('summary', {}).get('coleccion_mayor', '')} ({snapshot.get('summary', {}).get('coleccion_mayor_mb', 0.0)} MB)",
        '',
        'RECOMENDACIONES',
    ]
    recs = snapshot.get('recommendations') or []
    for rec in recs:
        lines.append(f'- {rec}')
    lines.extend(['', 'COLECCIONES'])
    for row in snapshot.get('rows') or []:
        lines.append(f"- {row.get('coleccion', '')}: registros={row.get('registros', 0)} | tamaño={row.get('size_mb', 0.0)} MB | alerta={'Sí' if row.get('hotspot') else 'No'}")
    lines.extend(['', 'DIRECTORIOS'])
    for row in snapshot.get('directories') or []:
        lines.append(f"- {row.get('directorio', '')}: archivos={row.get('archivos', 0)} | tamaño={row.get('size_mb', 0.0)} MB | ruta={row.get('path', '')}")
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(lines))
    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(json_path, arcname=os.path.basename(json_path))
        zf.write(txt_path, arcname=os.path.basename(txt_path))
    return {'snapshot': snapshot, 'json_path': json_path, 'txt_path': txt_path, 'zip_path': zip_path}


def limpiar_temporales_seguro(*, base_dir: str | None = None) -> dict[str, Any]:
    bdir = base_dir or cfg.BASE_DIR
    removed_files = 0
    removed_dirs = 0
    freed_bytes = 0
    targets = [
        os.path.join(bdir, 'TMP'),
        os.path.join(bdir, 'TEMP'),
        os.path.join(bdir, 'REPORTES', 'TMP'),
        os.path.join(bdir, 'REPORTES', 'TEMP'),
        os.path.join(bdir, '__pycache__'),
    ]
    for folder in targets:
        if not os.path.exists(folder):
            continue
        for name in list(os.listdir(folder)):
            full = os.path.join(folder, name)
            try:
                if os.path.isfile(full):
                    freed_bytes += _safe_size(full)
                    os.remove(full)
                    removed_files += 1
                elif os.path.isdir(full):
                    stats = _dir_stats(full)
                    freed_bytes += int(stats.get('size_bytes') or 0)
                    shutil.rmtree(full, ignore_errors=True)
                    removed_dirs += 1
            except Exception:
                pass
    for probe in (bdir, os.path.join(bdir, 'REPORTES')):
        if not os.path.exists(probe):
            continue
        for name in os.listdir(probe):
            full = os.path.join(probe, name)
            low = name.lower()
            if not os.path.isfile(full):
                continue
            if low.endswith('.tmp') or low.endswith('.temp'):
                try:
                    freed_bytes += _safe_size(full)
                    os.remove(full)
                    removed_files += 1
                except Exception:
                    pass
    return {
        'removed_files': removed_files,
        'removed_dirs': removed_dirs,
        'freed_bytes': freed_bytes,
        'freed_mb': _bytes_to_mb(freed_bytes),
    }
