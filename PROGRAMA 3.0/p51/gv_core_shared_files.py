# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import sys
import tempfile
import time
from dataclasses import asdict, dataclass
from datetime import datetime
from typing import Any

import gv_core_config as cfg

ARCHIVO_SHARED_FILES_CONFIG = os.path.join(cfg.BASE_DIR, 'archivos_compartidos_config.json')


def _default_fallback_root() -> str:
    return os.path.join(cfg.BASE_DIR, 'ARCHIVOS_COMPARTIDOS_LOCAL')


@dataclass
class SharedFilesConfig:
    enabled: bool = False
    display_name: str = 'Carpeta compartida central'
    shared_root: str = ''
    pdf_subdir: str = 'PDFS'
    general_subdir: str = 'ARCHIVOS'
    metadata_subdir: str = 'METADATOS'
    local_fallback_root: str = ''
    last_validation_at: str = ''
    last_validation_ok: bool = False
    last_validation_summary: str = ''
    last_validation_kind: str = ''

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> 'SharedFilesConfig':
        raw = dict(data or {})
        fallback_root = str(raw.get('local_fallback_root') or '').strip() or _default_fallback_root()
        return cls(
            enabled=bool(raw.get('enabled', False)),
            display_name=str(raw.get('display_name') or 'Carpeta compartida central').strip() or 'Carpeta compartida central',
            shared_root=normalize_path_text(raw.get('shared_root') or ''),
            pdf_subdir=normalize_subdir_text(raw.get('pdf_subdir') or 'PDFS', default='PDFS'),
            general_subdir=normalize_subdir_text(raw.get('general_subdir') or 'ARCHIVOS', default='ARCHIVOS'),
            metadata_subdir=normalize_subdir_text(raw.get('metadata_subdir') or 'METADATOS', default='METADATOS'),
            local_fallback_root=normalize_path_text(fallback_root),
            last_validation_at=str(raw.get('last_validation_at') or '').strip(),
            last_validation_ok=bool(raw.get('last_validation_ok', False)),
            last_validation_summary=str(raw.get('last_validation_summary') or '').strip(),
            last_validation_kind=str(raw.get('last_validation_kind') or '').strip(),
        )


def normalize_path_text(value: Any) -> str:
    text = str(value or '').strip().strip('"').strip("'")
    if not text:
        return ''
    text = os.path.expandvars(os.path.expanduser(text))
    try:
        return os.path.normpath(text)
    except Exception:
        return text


def normalize_subdir_text(value: Any, default: str = '') -> str:
    text = str(value or '').strip().replace('\\', '/').strip('/')
    if not text:
        text = default
    text = '/'.join([part.strip() for part in text.split('/') if str(part).strip()])
    return text or default


def _read_json(path: str, default: Any):
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            return json.load(fh)
    except Exception:
        return default


def load_shared_files_config(path: str = ARCHIVO_SHARED_FILES_CONFIG) -> SharedFilesConfig:
    return SharedFilesConfig.from_dict(_read_json(path, {}))


def exportable_shared_files_config(config: SharedFilesConfig | dict[str, Any] | None = None) -> dict[str, Any]:
    cfg_obj = config if isinstance(config, SharedFilesConfig) else SharedFilesConfig.from_dict(config)
    data = asdict(cfg_obj)
    data['shared_root'] = normalize_path_text(data.get('shared_root'))
    data['local_fallback_root'] = normalize_path_text(data.get('local_fallback_root') or _default_fallback_root())
    data['pdf_subdir'] = normalize_subdir_text(data.get('pdf_subdir'), default='PDFS')
    data['general_subdir'] = normalize_subdir_text(data.get('general_subdir'), default='ARCHIVOS')
    data['metadata_subdir'] = normalize_subdir_text(data.get('metadata_subdir'), default='METADATOS')
    return data


def save_shared_files_config(config: SharedFilesConfig | dict[str, Any], path: str = ARCHIVO_SHARED_FILES_CONFIG) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    data = exportable_shared_files_config(config)
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return path


def build_shared_paths(config: SharedFilesConfig | dict[str, Any] | None = None) -> dict[str, str]:
    cfg_obj = config if isinstance(config, SharedFilesConfig) else SharedFilesConfig.from_dict(config)
    root = normalize_path_text(cfg_obj.shared_root)
    fallback_root = normalize_path_text(cfg_obj.local_fallback_root or _default_fallback_root())
    out = {
        'shared_root': root,
        'pdf_root': os.path.join(root, cfg_obj.pdf_subdir) if root else '',
        'general_root': os.path.join(root, cfg_obj.general_subdir) if root else '',
        'metadata_root': os.path.join(root, cfg_obj.metadata_subdir) if root else '',
        'local_fallback_root': fallback_root,
    }
    return {k: normalize_path_text(v) for k, v in out.items()}


def resolve_shared_files_config_source(source: Any = None) -> dict[str, Any]:
    if isinstance(source, SharedFilesConfig):
        return exportable_shared_files_config(source)
    if isinstance(source, dict):
        return exportable_shared_files_config(source)
    if source is not None:
        getter = getattr(source, '_pro14a_shared_files_current_config', None)
        if callable(getter):
            try:
                return exportable_shared_files_config(getter())
            except Exception:
                pass
        cached = getattr(source, '_pro14a_shared_files_cfg', None)
        if isinstance(cached, dict):
            try:
                return exportable_shared_files_config(cached)
            except Exception:
                pass
    return exportable_shared_files_config(load_shared_files_config())


def shared_files_enabled(source: Any = None) -> bool:
    cfg_data = resolve_shared_files_config_source(source)
    return bool(cfg_data.get('enabled')) and bool(str(cfg_data.get('shared_root') or '').strip())


def shared_files_root_for(source: Any = None, kind: str = 'pdf') -> str:
    cfg_data = resolve_shared_files_config_source(source)
    if not shared_files_enabled(cfg_data):
        return ''
    paths = build_shared_paths(cfg_data)
    key = {
        'pdf': 'pdf_root',
        'general': 'general_root',
        'metadata': 'metadata_root',
    }.get(str(kind or 'pdf').strip().lower(), 'shared_root')
    return normalize_path_text(paths.get(key) or paths.get('shared_root') or '')


def _shared_year_month_parts(fecha_text: str) -> tuple[str, str]:
    from gv_core_utils import carpeta_mes_anio_desde_fecha_str, hoy_str, parse_fecha_ddmmyyyy

    fecha_norm = str(fecha_text or '').strip() or hoy_str()
    dt = parse_fecha_ddmmyyyy(fecha_norm)
    if dt is None:
        dt = parse_fecha_ddmmyyyy(hoy_str())
    year = f'{dt.year:04d}' if dt is not None else '0000'
    month_folder = carpeta_mes_anio_desde_fecha_str(fecha_norm)
    return year, month_folder


def build_shared_document_folder(
    source: Any = None,
    *,
    kind: str = 'pdf',
    tipo: str = 'ARCHIVOS',
    entidad: str = '',
    fecha: str = '',
    usar_entidad: bool = True,
    usar_fecha: bool = True,
    subfolders: list[str] | None = None,
    create: bool = True,
) -> str:
    root = shared_files_root_for(source, kind=kind)
    if not root:
        return ''

    from gv_core_utils import sanitize_name

    tipo_folder = sanitize_name(str(tipo or 'ARCHIVOS').strip()) or 'ARCHIVOS'
    parts = [root, tipo_folder]

    entidad_txt = str(entidad or '').strip()
    if usar_entidad and entidad_txt:
        entidad_folder = 'CONSUMIDOR FINAL' if entidad_txt.upper().startswith('CONSUMIDOR FINAL') else (sanitize_name(entidad_txt) or 'SIN ENTIDAD')
        parts.append(entidad_folder)

    if usar_fecha:
        year, month_folder = _shared_year_month_parts(str(fecha or ''))
        parts.extend([year, month_folder])

    for piece in list(subfolders or []):
        part = sanitize_name(str(piece or '').strip())
        if part:
            parts.append(part)

    folder = normalize_path_text(os.path.join(*parts))
    if create:
        os.makedirs(folder, exist_ok=True)
    return folder


def _windows_drive_type(path: str) -> tuple[str, str]:
    if not str(sys.platform).lower().startswith('win'):
        return '', ''
    drive, _tail = os.path.splitdrive(path)
    root = str(drive or '').strip()
    if not root:
        return '', ''
    root = root if root.endswith('\\') else root + '\\'
    try:
        import ctypes
        code = int(ctypes.windll.kernel32.GetDriveTypeW(root))
    except Exception:
        return '', ''
    label_by_code = {
        0: 'desconocido',
        1: 'sin_raiz',
        2: 'removible',
        3: 'fijo',
        4: 'red',
        5: 'cdrom',
        6: 'ramdisk',
    }
    return str(code), label_by_code.get(code, 'desconocido')


def classify_shared_path(path: str) -> dict[str, Any]:
    text = normalize_path_text(path)
    exists = bool(text) and os.path.exists(text)
    is_dir = bool(text) and os.path.isdir(text)
    absolute = bool(text) and os.path.isabs(text)
    drive, _tail = os.path.splitdrive(text)
    warnings: list[str] = []
    recommendations: list[str] = []
    classification = 'sin_ruta'
    summary = 'Sin ruta configurada'
    is_network = False
    is_local = False
    drive_type_code, drive_type_name = _windows_drive_type(text)

    if not text:
        warnings.append('Todavía no hay una carpeta central configurada.')
        recommendations.append('Definí una ruta absoluta para preparar el almacenamiento compartido.')
    elif text.startswith('\\\\') or text.startswith('//'):
        classification = 'red_unc'
        summary = 'Ruta UNC de red compartida'
        is_network = True
    elif not absolute:
        classification = 'relativa'
        summary = 'Ruta relativa al contexto actual'
        warnings.append('La ruta es relativa. Conviene usar una ruta absoluta para evitar diferencias entre PCs.')
        recommendations.append('Usá una ruta UNC o una unidad de red mapeada igual en todas las PCs.')
    elif drive_type_name == 'red':
        classification = 'unidad_red_mapeada'
        summary = 'Unidad de red mapeada'
        is_network = True
    elif drive_type_name == 'fijo':
        classification = 'local_fijo'
        summary = 'Disco local de esta PC'
        is_local = True
    elif drive_type_name == 'removible':
        classification = 'removible'
        summary = 'Unidad removible / externa'
        warnings.append('La ruta está en una unidad removible. No es recomendable como carpeta central multi-PC.')
    elif drive_type_name == 'cdrom':
        classification = 'solo_lectura'
        summary = 'Unidad de solo lectura'
        warnings.append('La ruta apunta a una unidad de solo lectura.')
    else:
        classification = 'local_o_indeterminado'
        summary = 'Ruta local o no clasificada como compartida'
        is_local = True

    if text and not exists:
        warnings.append('La carpeta todavía no existe. Se podrá crear al validar lectura y escritura.')
    if text and exists and not is_dir:
        warnings.append('La ruta existe pero no es una carpeta.')
    if text and absolute and not is_network and is_local:
        warnings.append('La ruta configurada parece local a esta PC y no una carpeta compartida de red.')
        recommendations.append('Para uso multi-PC conviene una ruta UNC (\\\\servidor\\recurso) o una unidad de red mapeada.')
    if text and is_network:
        recommendations.append('Verificá que todas las PCs usen exactamente la misma ruta compartida.')

    return {
        'path': text,
        'exists': exists,
        'is_dir': is_dir,
        'absolute': absolute,
        'drive': drive,
        'drive_type_code': drive_type_code,
        'drive_type_name': drive_type_name,
        'classification': classification,
        'summary': summary,
        'is_network': is_network,
        'is_local': is_local,
        'warnings': warnings,
        'recommendations': recommendations,
    }


def diagnose_shared_files_config(config: SharedFilesConfig | dict[str, Any] | None = None) -> dict[str, Any]:
    cfg_obj = config if isinstance(config, SharedFilesConfig) else SharedFilesConfig.from_dict(config)
    exported = exportable_shared_files_config(cfg_obj)
    paths = build_shared_paths(cfg_obj)
    path_info = classify_shared_path(exported.get('shared_root') or '')
    warnings = list(path_info.get('warnings') or [])
    recommendations = list(path_info.get('recommendations') or [])

    if exported.get('enabled') and not exported.get('shared_root'):
        warnings.append('La opción de carpeta compartida está habilitada pero la ruta central está vacía.')
    if not exported.get('enabled'):
        recommendations.append('La configuración puede guardarse deshabilitada hasta terminar la validación inicial.')
    for key, label in (
        ('pdf_subdir', 'PDFs'),
        ('general_subdir', 'Archivos generales'),
        ('metadata_subdir', 'Metadatos'),
    ):
        if not exported.get(key):
            warnings.append(f'La subcarpeta de {label.lower()} quedó vacía. Se usará un valor por defecto.')
    if not paths.get('local_fallback_root'):
        warnings.append('No hay carpeta fallback local definida.')
    summary = path_info.get('summary') or 'Configuración lista para revisar'
    return {
        'config': exported,
        'paths': paths,
        'path_info': path_info,
        'warnings': warnings,
        'recommendations': recommendations,
        'summary': summary,
    }


def validate_shared_files_access(config: SharedFilesConfig | dict[str, Any] | None = None) -> dict[str, Any]:
    snap = diagnose_shared_files_config(config)
    cfg_data = dict(snap.get('config') or {})
    root = str((snap.get('paths') or {}).get('shared_root') or '').strip()
    pdf_root = str((snap.get('paths') or {}).get('pdf_root') or '').strip()
    general_root = str((snap.get('paths') or {}).get('general_root') or '').strip()
    metadata_root = str((snap.get('paths') or {}).get('metadata_root') or '').strip()
    fallback_root = str((snap.get('paths') or {}).get('local_fallback_root') or '').strip()
    created_dirs: list[str] = []
    errors: list[str] = []
    read_ok = False
    write_ok = False
    cleanup_ok = False
    test_file = ''

    if not root:
        errors.append('No hay una ruta central configurada para validar.')
    else:
        if os.path.exists(root) and not os.path.isdir(root):
            errors.append('La ruta central existe pero no es una carpeta.')
        else:
            for target in (root, pdf_root, general_root, metadata_root):
                if not target:
                    continue
                if not os.path.exists(target):
                    os.makedirs(target, exist_ok=True)
                    created_dirs.append(target)
                elif not os.path.isdir(target):
                    errors.append(f'La ruta no es una carpeta: {target}')
            try:
                os.listdir(root)
                read_ok = True
            except Exception as exc:
                errors.append(f'No se pudo leer la carpeta central: {type(exc).__name__}: {exc}')
            if read_ok:
                try:
                    os.makedirs(metadata_root, exist_ok=True)
                    fd, tmp = tempfile.mkstemp(prefix='gv_shared_test_', suffix='.tmp', dir=metadata_root or root)
                    test_file = normalize_path_text(tmp)
                    with os.fdopen(fd, 'w', encoding='utf-8') as fh:
                        fh.write(f'PRUEBA_GESTION_4|{datetime.now().isoformat()}|{time.time()}')
                    with open(test_file, 'r', encoding='utf-8') as fh:
                        _ = fh.read()
                    write_ok = True
                    try:
                        os.remove(test_file)
                        cleanup_ok = True
                    except Exception:
                        cleanup_ok = False
                except Exception as exc:
                    errors.append(f'No se pudo escribir en la carpeta central: {type(exc).__name__}: {exc}')

    fallback_ready = False
    if fallback_root:
        try:
            os.makedirs(fallback_root, exist_ok=True)
            fallback_ready = os.path.isdir(fallback_root)
        except Exception as exc:
            errors.append(f'No se pudo preparar la carpeta fallback local: {type(exc).__name__}: {exc}')

    ok = bool(root) and not errors and read_ok and write_ok
    summary = 'Lectura y escritura correctas en la carpeta central.' if ok else ('Validación incompleta o con errores.' if root else 'Validación no ejecutada: falta ruta central.')
    return {
        'ok': ok,
        'summary': summary,
        'timestamp': datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
        'config': cfg_data,
        'diagnostic': snap,
        'read_ok': read_ok,
        'write_ok': write_ok,
        'cleanup_ok': cleanup_ok,
        'fallback_ready': fallback_ready,
        'created_dirs': created_dirs,
        'errors': errors,
        'test_file': test_file,
    }


def format_shared_files_diagnostic(data: dict[str, Any], validation: dict[str, Any] | None = None) -> str:
    snap = dict(data or {})
    cfg_data = dict(snap.get('config') or {})
    paths = dict(snap.get('paths') or {})
    path_info = dict(snap.get('path_info') or {})
    lines = [
        'PRO_14 Paso 14D - Carpeta compartida y visualización común de archivos',
        '',
        'Configuración actual:',
        f"- Habilitado: {'Sí' if bool(cfg_data.get('enabled')) else 'No'}",
        f"- Nombre visible: {cfg_data.get('display_name', '')}",
        f"- Ruta central: {cfg_data.get('shared_root', '') or '(sin definir)'}",
        f"- Subcarpeta PDFs: {cfg_data.get('pdf_subdir', '')}",
        f"- Subcarpeta archivos generales: {cfg_data.get('general_subdir', '')}",
        f"- Subcarpeta metadatos: {cfg_data.get('metadata_subdir', '')}",
        f"- Fallback local: {cfg_data.get('local_fallback_root', '')}",
        '',
        'Diagnóstico de ruta:',
        f"- Clasificación: {path_info.get('classification', '')}",
        f"- Resumen: {path_info.get('summary', '')}",
        f"- Existe: {'Sí' if path_info.get('exists') else 'No'}",
        f"- Es carpeta: {'Sí' if path_info.get('is_dir') else 'No'}",
        f"- Absoluta: {'Sí' if path_info.get('absolute') else 'No'}",
        f"- Red / compartida: {'Sí' if path_info.get('is_network') else 'No'}",
    ]
    if path_info.get('drive'):
        lines.append(f"- Unidad: {path_info.get('drive')}")
    if path_info.get('drive_type_name'):
        lines.append(f"- Tipo de unidad: {path_info.get('drive_type_name')}")
    lines.extend([
        '',
        'Rutas efectivas preparadas:',
        f"- Raíz compartida: {paths.get('shared_root', '') or '(sin definir)'}",
        f"- PDFs: {paths.get('pdf_root', '') or '(sin definir)'}",
        f"- Archivos generales: {paths.get('general_root', '') or '(sin definir)'}",
        f"- Metadatos: {paths.get('metadata_root', '') or '(sin definir)'}",
        f"- Fallback local: {paths.get('local_fallback_root', '') or '(sin definir)'}",
    ])
    warnings = list(snap.get('warnings') or [])
    recommendations = list(snap.get('recommendations') or [])
    if warnings:
        lines.extend(['', 'Advertencias:'])
        lines.extend([f'- {item}' for item in warnings])
    if recommendations:
        lines.extend(['', 'Recomendaciones:'])
        lines.extend([f'- {item}' for item in recommendations])
    if validation:
        lines.extend(['', 'Última validación de acceso:'])
        lines.append(f"- Fecha: {validation.get('timestamp', '')}")
        lines.append(f"- Estado general: {'OK' if validation.get('ok') else 'Con observaciones'}")
        lines.append(f"- Lectura: {'OK' if validation.get('read_ok') else 'No'}")
        lines.append(f"- Escritura: {'OK' if validation.get('write_ok') else 'No'}")
        lines.append(f"- Limpieza archivo prueba: {'OK' if validation.get('cleanup_ok') else 'Pendiente / no'}")
        lines.append(f"- Fallback local listo: {'Sí' if validation.get('fallback_ready') else 'No'}")
        if validation.get('created_dirs'):
            lines.append('- Carpetas creadas:')
            lines.extend([f'  * {item}' for item in validation.get('created_dirs') or []])
        if validation.get('errors'):
            lines.append('- Errores:')
            lines.extend([f'  * {item}' for item in validation.get('errors') or []])
    last_summary = str(cfg_data.get('last_validation_summary') or '').strip()
    if last_summary and not validation:
        lines.extend(['', 'Último resultado guardado:'])
        lines.append(f"- Fecha: {cfg_data.get('last_validation_at', '') or '(sin fecha)'}")
        lines.append(f"- Estado: {'OK' if cfg_data.get('last_validation_ok') else 'Con observaciones'}")
        lines.append(f"- Resumen: {last_summary}")
    return '\n'.join(lines)


LOCAL_METADATA_REGISTRY_ROOT = os.path.join(cfg.BASE_DIR, 'METADATOS_ARCHIVOS_GENERADOS')
DEFAULT_GENERATED_FILES_REGISTRY = {
    '_meta': {'next_id': 1, 'version': 1, 'last_registered_at': '', 'last_file_key': ''},
    'items': [],
}


def default_generated_files_registry() -> dict[str, Any]:
    return copy.deepcopy(DEFAULT_GENERATED_FILES_REGISTRY)


def ensure_generated_files_registry_shape(data: Any = None) -> dict[str, Any]:
    base = default_generated_files_registry()
    payload = dict(data or {}) if isinstance(data, dict) else {}
    meta = payload.get('_meta')
    if not isinstance(meta, dict):
        meta = {}
    out_meta = dict(base.get('_meta') or {})
    out_meta.update(meta)
    try:
        out_meta['next_id'] = max(1, int(out_meta.get('next_id') or 1))
    except Exception:
        out_meta['next_id'] = 1
    try:
        out_meta['version'] = max(1, int(out_meta.get('version') or 1))
    except Exception:
        out_meta['version'] = 1
    items = payload.get('items')
    if not isinstance(items, list):
        items = []
    normalized_items: list[dict[str, Any]] = []
    for item in items:
        if isinstance(item, dict):
            normalized_items.append(dict(item))
    return {'_meta': out_meta, 'items': normalized_items}


def load_generated_files_registry(source: Any = None) -> dict[str, Any]:
    default = default_generated_files_registry()
    if source is not None:
        loader = getattr(source, '_repo_load_shaped_collection', None)
        if callable(loader):
            try:
                return ensure_generated_files_registry_shape(loader('archivos_generados', default))
            except Exception:
                pass
        loader = getattr(source, '_repo_load_collection', None)
        if callable(loader):
            try:
                return ensure_generated_files_registry_shape(loader('archivos_generados', default))
            except Exception:
                pass
        loader = getattr(source, '_repo_load_archivos_generados', None)
        if callable(loader):
            try:
                return ensure_generated_files_registry_shape(loader())
            except Exception:
                pass
    return ensure_generated_files_registry_shape(_read_json(getattr(cfg, 'ARCHIVO_ARCHIVOS_GENERADOS', os.path.join(cfg.BASE_DIR, 'archivos_generados.json')), default))


def save_generated_files_registry(source: Any, payload: dict[str, Any]) -> dict[str, Any]:
    data = ensure_generated_files_registry_shape(payload)
    if source is not None:
        saver = getattr(source, '_repo_save_shaped_collection', None)
        if callable(saver):
            saver('archivos_generados', data)
            return data
        saver = getattr(source, '_repo_save_collection', None)
        if callable(saver):
            saver('archivos_generados', data)
            return data
        saver = getattr(source, '_repo_save_archivos_generados', None)
        if callable(saver):
            saver(data)
            return data
    path = getattr(cfg, 'ARCHIVO_ARCHIVOS_GENERADOS', os.path.join(cfg.BASE_DIR, 'archivos_generados.json'))
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return data


def _generated_now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _generated_actor_snapshot(source: Any = None) -> dict[str, Any]:
    actor = dict(getattr(source, 'usuario_actual', {}) or {}) if source is not None else {}
    return {
        'id': int(actor.get('id') or 0) if str(actor.get('id') or '').strip() else 0,
        'usuario': str(actor.get('usuario') or '').strip(),
        'nombre': str(actor.get('nombre') or '').strip(),
        'rol': str(actor.get('rol') or '').strip(),
        'host': os.environ.get('COMPUTERNAME') or os.environ.get('HOSTNAME') or '',
    }


def _generated_backend_mode(source: Any = None) -> str:
    try:
        return str(getattr(getattr(source, 'data_backend', None), 'mode', '') or '').strip() or 'local_json'
    except Exception:
        return 'local_json'


def _safe_iso_from_timestamp(ts: float | int | None) -> str:
    try:
        return datetime.fromtimestamp(float(ts or 0)).isoformat(timespec='seconds')
    except Exception:
        return ''


def _path_inside(base: str, path: str) -> bool:
    base_norm = normalize_path_text(base)
    path_norm = normalize_path_text(path)
    if not base_norm or not path_norm:
        return False
    try:
        return os.path.commonpath([base_norm, path_norm]) == base_norm
    except Exception:
        return False


def _safe_relpath(path: str, base: str) -> str:
    try:
        return os.path.relpath(path, base).replace('\\', '/')
    except Exception:
        return ''


def _build_metadata_root(source: Any = None) -> str:
    cfg_data = resolve_shared_files_config_source(source)
    paths = build_shared_paths(cfg_data)
    root = normalize_path_text(paths.get('metadata_root') or '')
    if root:
        return root
    fallback_root = normalize_path_text(paths.get('local_fallback_root') or _default_fallback_root())
    if fallback_root:
        return normalize_path_text(os.path.join(fallback_root, 'METADATOS'))
    return normalize_path_text(LOCAL_METADATA_REGISTRY_ROOT)


def build_generated_metadata_folder(
    source: Any = None,
    *,
    tipo: str = 'ARCHIVOS',
    entidad: str = '',
    fecha: str = '',
    usar_entidad: bool = True,
    usar_fecha: bool = True,
    subfolders: list[str] | None = None,
    create: bool = True,
) -> str:
    from gv_core_utils import sanitize_name

    root = _build_metadata_root(source)
    tipo_folder = sanitize_name(str(tipo or 'ARCHIVOS').strip()) or 'ARCHIVOS'
    parts = [root, tipo_folder]

    entidad_txt = str(entidad or '').strip()
    if usar_entidad and entidad_txt:
        entidad_folder = 'CONSUMIDOR FINAL' if entidad_txt.upper().startswith('CONSUMIDOR FINAL') else (sanitize_name(entidad_txt) or 'SIN ENTIDAD')
        parts.append(entidad_folder)

    if usar_fecha:
        year, month_folder = _shared_year_month_parts(str(fecha or ''))
        parts.extend([year, month_folder])

    for piece in list(subfolders or []):
        part = sanitize_name(str(piece or '').strip())
        if part:
            parts.append(part)

    folder = normalize_path_text(os.path.join(*parts))
    if create:
        os.makedirs(folder, exist_ok=True)
    return folder


def _generated_file_stats(path: str) -> dict[str, Any]:
    exists = os.path.exists(path)
    is_file = os.path.isfile(path)
    size = 0
    mtime = ''
    if exists and is_file:
        try:
            stat = os.stat(path)
            size = int(stat.st_size or 0)
            mtime = _safe_iso_from_timestamp(stat.st_mtime)
        except Exception:
            pass
    base_name = os.path.basename(path)
    name_no_ext, ext = os.path.splitext(base_name)
    return {
        'exists': exists,
        'is_file': is_file,
        'size_bytes': size,
        'modified_at': mtime,
        'filename': base_name,
        'stem': name_no_ext,
        'extension': ext.lower(),
    }


def _record_file_key(path: str) -> str:
    return normalize_path_text(path).replace('\\', '/').lower()


def _join_if_relative(root: str, rel_path: str) -> str:
    base = normalize_path_text(root)
    rel = normalize_path_text(rel_path)
    if not base or not rel:
        return ''
    if os.path.isabs(rel):
        return rel
    return normalize_path_text(os.path.join(base, rel))


def _unique_paths(paths: list[str] | tuple[str, ...] | None) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    for raw in list(paths or []):
        path_txt = normalize_path_text(raw)
        if not path_txt:
            continue
        key = path_txt.replace('\\', '/').lower()
        if key in seen:
            continue
        seen.add(key)
        out.append(path_txt)
    return out


def _first_existing_file(paths: list[str] | tuple[str, ...] | None) -> str:
    for candidate in _unique_paths(paths):
        try:
            if os.path.isfile(candidate):
                return candidate
        except Exception:
            continue
    return ''


def _first_existing_dir(paths: list[str] | tuple[str, ...] | None) -> str:
    for candidate in _unique_paths(paths):
        try:
            if os.path.isdir(candidate):
                return candidate
        except Exception:
            continue
    return ''


def resolve_generated_file_access_paths(source: Any = None, item: dict[str, Any] | None = None) -> dict[str, Any]:
    data = dict(item or {})
    cfg_data = resolve_shared_files_config_source(source)
    shared_paths = build_shared_paths(cfg_data)
    shared_root = normalize_path_text(shared_paths.get('shared_root') or '')
    metadata_root = normalize_path_text(shared_paths.get('metadata_root') or '')
    kind_txt = str(data.get('kind') or 'pdf').strip().lower() or 'pdf'
    kind_root = normalize_path_text(shared_files_root_for(cfg_data, kind=kind_txt) or '')

    abs_file = normalize_path_text(data.get('ruta_absoluta') or '')
    rel_shared = str(data.get('ruta_relativa_compartida') or '').strip().replace('/', os.sep).replace('\\', os.sep)
    rel_kind = str(data.get('ruta_relativa_tipo') or '').strip().replace('/', os.sep).replace('\\', os.sep)
    abs_meta = normalize_path_text(data.get('metadata_path') or '')
    rel_meta = str(data.get('metadata_relativa') or '').strip().replace('/', os.sep).replace('\\', os.sep)

    file_candidates = _unique_paths([
        abs_file,
        _join_if_relative(shared_root, rel_shared),
        _join_if_relative(kind_root, rel_kind),
    ])
    metadata_candidates = _unique_paths([
        abs_meta,
        _join_if_relative(metadata_root, rel_meta),
    ])

    resolved_file = _first_existing_file(file_candidates)
    resolved_meta = _first_existing_file(metadata_candidates)
    folder_candidates = []
    for candidate in file_candidates:
        folder_candidates.append(os.path.dirname(candidate) if candidate else '')
    for candidate in metadata_candidates:
        folder_candidates.append(os.path.dirname(candidate) if candidate else '')
    resolved_folder = _first_existing_dir(folder_candidates)

    return {
        'shared_root_actual': shared_root,
        'metadata_root_actual': metadata_root,
        'kind_root_actual': kind_root,
        'file_candidates': file_candidates,
        'metadata_candidates': metadata_candidates,
        'folder_candidates': _unique_paths(folder_candidates),
        'resolved_file_path': resolved_file,
        'resolved_metadata_path': resolved_meta,
        'resolved_folder_path': resolved_folder,
        'file_exists': bool(resolved_file),
        'metadata_exists': bool(resolved_meta),
        'folder_exists': bool(resolved_folder),
    }



# === PRO_16 FIX V119UI2: resolución liviana de PDFs/archivos compartidos multi-PC ===
def _v119ui2_log_pdf_resolver(evento: str, detalle: str = '') -> None:
    try:
        log_dir = os.path.join(cfg.BASE_DIR, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        path = os.path.join(log_dir, 'pdf_resolver_v119ui2.txt')
        with open(path, 'a', encoding='utf-8', errors='replace') as fh:
            fh.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {evento} | {detalle}\n")
    except Exception:
        pass


def _v119ui2_rel_after_marker(path: str, markers: list[str]) -> list[str]:
    """Devuelve rutas relativas a partir de marcadores conocidos, sin escanear carpetas."""
    txt = normalize_path_text(path).replace('\\', '/').strip('/')
    if not txt:
        return []
    parts = [x for x in txt.split('/') if x]
    out: list[str] = []
    markers_cf = [str(m or '').casefold() for m in markers if str(m or '').strip()]
    for i, part in enumerate(parts):
        if part.casefold() in markers_cf and i + 1 < len(parts):
            rel = '/'.join(parts[i + 1:])
            if rel and rel not in out:
                out.append(rel)
    return out


def _v119ui2_find_file_by_basename(root: str, basename: str, *, max_dirs: int = 1800, max_files: int = 12000) -> str:
    """Búsqueda por nombre SOLO para acciones explícitas de abrir/imprimir/enviar."""
    root = normalize_path_text(root)
    basename = str(basename or '').strip()
    if not root or not basename or not os.path.isdir(root):
        return ''
    scanned_dirs = 0
    scanned_files = 0
    target_cf = basename.casefold()
    try:
        for dirpath, dirnames, filenames in os.walk(root):
            scanned_dirs += 1
            scanned_files += len(filenames or [])
            for fn in filenames:
                if str(fn or '').casefold() == target_cf:
                    cand = normalize_path_text(os.path.join(dirpath, fn))
                    if os.path.isfile(cand):
                        return cand
            if scanned_dirs >= max_dirs or scanned_files >= max_files:
                break
    except Exception:
        return ''
    return ''


def _v119ui2_registry_candidates(source: Any = None, original_path: str = '') -> list[str]:
    original = normalize_path_text(original_path)
    basename = os.path.basename(original)
    if not original and not basename:
        return []
    out: list[str] = []
    try:
        payload = load_generated_files_registry(source)
        items = list((payload or {}).get('items') or [])
    except Exception:
        items = []
    original_key = _record_file_key(original) if original else ''
    basename_cf = str(basename or '').casefold()
    for item in items:
        if not isinstance(item, dict):
            continue
        match = False
        try:
            if original_key and str(item.get('file_key') or '') == original_key:
                match = True
            if original and normalize_path_text(item.get('ruta_absoluta') or '') == original:
                match = True
            if basename_cf and str(item.get('filename') or '').casefold() == basename_cf:
                match = True
        except Exception:
            pass
        if not match:
            continue
        try:
            access = resolve_generated_file_access_paths(source, item)
            resolved = str(access.get('resolved_file_path') or '').strip()
            if resolved:
                out.append(resolved)
            out.extend(list(access.get('file_candidates') or []))
        except Exception:
            pass
    return _unique_paths(out)


def resolve_existing_generated_path(source: Any = None, file_path: str = '', *, kind: str = 'pdf', search: bool = False) -> str:
    """
    Resuelve rutas de PDFs/archivos generados en entorno multi-PC sin castigar el arranque.

    V119UI2 recupera la apertura desde PC cliente, pero evita escaneos al inicio:
    - primero prueba la ruta original;
    - después reconstruye candidatos sobre la carpeta compartida actual;
    - solo si search=True, y normalmente por una acción explícita del usuario, consulta
      el registro archivos_generados y busca por nombre dentro de la carpeta compartida.
    """
    original = normalize_path_text(file_path)
    if not original:
        return ''
    try:
        if os.path.isfile(original):
            return original
    except Exception:
        pass

    cfg_data = resolve_shared_files_config_source(source)
    paths = build_shared_paths(cfg_data)
    shared_root = normalize_path_text(paths.get('shared_root') or '')
    pdf_root = normalize_path_text(paths.get('pdf_root') or '')
    general_root = normalize_path_text(paths.get('general_root') or '')
    fallback_root = normalize_path_text(paths.get('local_fallback_root') or '')
    kind_root = normalize_path_text(shared_files_root_for(cfg_data, kind=kind) or '')
    basename = os.path.basename(original)

    candidates: list[str] = [original]

    rels: list[str] = []
    rels.extend(_v119ui2_rel_after_marker(original, ['PDFS', 'PDF', 'ARCHIVOS', 'ARCHIVOS_GENERADOS']))
    for marker in ['FACTURAS', 'REMITOS', 'ORDENES', 'ÓRDENES', 'ORDENES DE SERVICIO', 'ÓRDENES DE SERVICIO', 'RESUMENES', 'RESÚMENES', 'RECIBOS', 'PRESUPUESTOS', 'COMPRAS', 'PEDIDOS', 'CHEQUES']:
        rels.extend(_v119ui2_rel_after_marker(original, [marker]))

    for rel in rels:
        rel_norm = str(rel or '').replace('/', os.sep).replace('\\', os.sep).strip(os.sep)
        if not rel_norm:
            continue
        for root in (kind_root, pdf_root, shared_root, general_root, fallback_root):
            if root:
                candidates.append(normalize_path_text(os.path.join(root, rel_norm)))

    if search:
        candidates.extend(_v119ui2_registry_candidates(source, original))

    for cand in _unique_paths(candidates):
        try:
            if os.path.isfile(cand):
                if normalize_path_text(cand) != original:
                    _v119ui2_log_pdf_resolver('RESUELTO', f'original={original} | resuelto={cand}')
                return normalize_path_text(cand)
        except Exception:
            continue

    if search and basename:
        for root in _unique_paths([kind_root, pdf_root, shared_root, general_root, fallback_root]):
            found = _v119ui2_find_file_by_basename(root, basename)
            if found:
                _v119ui2_log_pdf_resolver('RESUELTO_BUSQUEDA_NOMBRE', f'original={original} | resuelto={found}')
                return normalize_path_text(found)

    if search:
        _v119ui2_log_pdf_resolver('NO_RESUELTO', f'original={original} | shared_root={shared_root} | pdf_root={pdf_root}')
    return original




# === PRO_20 FIX V119VF1: apertura robusta PDFs compartidos desde cualquier PC ===
def _v119vf1_log_pdf_resolver(evento: str, detalle: str = '') -> None:
    try:
        log_dir = os.path.join(cfg.BASE_DIR, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        path = os.path.join(log_dir, 'pdf_resolver_v119vf1.txt')
        with open(path, 'a', encoding='utf-8', errors='replace') as fh:
            fh.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {evento} | {detalle}\n")
    except Exception:
        pass


def _v119vf1_split_parts(path: str) -> list[str]:
    txt = normalize_path_text(path).replace('\\', '/').strip()
    if not txt:
        return []
    return [x for x in txt.strip('/').split('/') if str(x).strip()]


def _v119vf1_rels_from_markers(path: str, markers: list[str]) -> list[str]:
    """Devuelve rutas relativas útiles, incluyendo y excluyendo el marcador.

    Ejemplos:
    C:/.../PDFS/FACTURAS/CLI/a.pdf -> FACTURAS/CLI/a.pdf
    C:/.../FACTURAS/CLI/a.pdf -> FACTURAS/CLI/a.pdf y CLI/a.pdf
    """
    parts = _v119vf1_split_parts(path)
    if not parts:
        return []
    markers_cf = [str(m or '').strip().casefold() for m in markers if str(m or '').strip()]
    out: list[str] = []
    for i, part in enumerate(parts):
        if part.casefold() not in markers_cf:
            continue
        if i + 1 < len(parts):
            excl = '/'.join(parts[i + 1:])
            if excl and excl not in out:
                out.append(excl)
        incl = '/'.join(parts[i:])
        if incl and incl not in out:
            out.append(incl)
    return out


def _v119vf1_candidate_roots(cfg_data: dict[str, Any], kind: str = 'pdf') -> list[str]:
    try:
        paths = build_shared_paths(cfg_data)
    except Exception:
        paths = {}
    roots = [
        shared_files_root_for(cfg_data, kind=kind),
        paths.get('pdf_root') or '',
        paths.get('shared_root') or '',
        paths.get('general_root') or '',
        paths.get('local_fallback_root') or '',
    ]
    try:
        # Fallback histórico por si la configuración actual todavía no está completa.
        roots.append(_default_fallback_root())
    except Exception:
        pass
    return _unique_paths([normalize_path_text(x) for x in roots if str(x or '').strip()])


def _v119vf1_file_candidates(source: Any = None, original_path: str = '', *, kind: str = 'pdf', search: bool = False) -> list[str]:
    original = normalize_path_text(original_path)
    if not original:
        return []
    cfg_data = resolve_shared_files_config_source(source)
    paths = build_shared_paths(cfg_data)
    shared_root = normalize_path_text(paths.get('shared_root') or '')
    pdf_root = normalize_path_text(paths.get('pdf_root') or '')
    general_root = normalize_path_text(paths.get('general_root') or '')
    kind_root = normalize_path_text(shared_files_root_for(cfg_data, kind=kind) or '')
    fallback_root = normalize_path_text(paths.get('local_fallback_root') or '')

    roots = _unique_paths([kind_root, pdf_root, shared_root, general_root, fallback_root, _default_fallback_root()])
    candidates: list[str] = [original]

    # Si guardó una ruta relativa, probarla dentro de todas las raíces vigentes.
    try:
        if original and not os.path.isabs(original):
            rel = original.strip('\\/').replace('/', os.sep).replace('\\', os.sep)
            for root in roots:
                candidates.append(os.path.join(root, rel))
    except Exception:
        pass

    # Si la ruta original estaba bajo otra raíz compartida/local, reconstruirla contra la raíz actual.
    for old_root in _unique_paths([
        shared_root, pdf_root, general_root, fallback_root,
        str(cfg_data.get('shared_root') or ''),
        str(cfg_data.get('local_fallback_root') or ''),
    ]):
        try:
            if old_root and _path_inside(old_root, original):
                rel = _safe_relpath(original, old_root)
                if rel:
                    for root in roots:
                        candidates.append(os.path.join(root, rel))
        except Exception:
            pass

    # Reconstrucción por marcadores conocidos. Esto cubre rutas generadas en otra PC:
    # C:\GESTION VARITAMBO\PDFS\FACTURAS\... -> \\SERVIDOR\Compartida\PDFS\FACTURAS\...
    cfg_markers = [
        cfg_data.get('pdf_subdir') or 'PDFS',
        cfg_data.get('general_subdir') or 'ARCHIVOS',
        cfg_data.get('metadata_subdir') or 'METADATOS',
    ]
    root_markers = ['PDFS', 'PDF', 'ARCHIVOS', 'ARCHIVOS_GENERADOS', 'ARCHIVOS COMPARTIDOS', 'ARCHIVOS_COMPARTIDOS_LOCAL']
    app_markers = ['GestionVaritambo', 'GESTION VARITAMBO', 'Gestion Varitambo']
    tipo_markers = [
        'FACTURAS', 'FACTURA', 'REMITOS', 'REMITO', 'ORDENES', 'ÓRDENES',
        'ORDENES DE SERVICIO', 'ÓRDENES DE SERVICIO', 'ORDENES_SERVICIO',
        'RESUMENES', 'RESÚMENES', 'RECIBOS', 'PRESUPUESTOS', 'PRESUPUESTO',
        'COMPRAS', 'PEDIDOS', 'CHEQUES', 'PROVEEDORES', 'CLIENTES',
    ]

    rels: list[str] = []
    rels.extend(_v119vf1_rels_from_markers(original, [str(x) for x in cfg_markers + root_markers if str(x or '').strip()]))
    rels.extend(_v119vf1_rels_from_markers(original, app_markers))
    # Para tipo de documento, sirve principalmente la versión CON marcador: FACTURAS/Cliente/archivo.pdf.
    for rel in _v119vf1_rels_from_markers(original, tipo_markers):
        rels.append(rel)

    for rel in _unique_paths(rels):
        rel_norm = str(rel or '').replace('/', os.sep).replace('\\', os.sep).strip(os.sep)
        if not rel_norm:
            continue
        for root in roots:
            candidates.append(os.path.join(root, rel_norm))
        # Si la rel ya empieza con PDFS, también probar desde shared_root; si no, probar dentro de PDFS.
        first = rel_norm.split(os.sep)[0].casefold() if rel_norm else ''
        pdf_sub = str(cfg_data.get('pdf_subdir') or 'PDFS').strip() or 'PDFS'
        if shared_root and first not in (pdf_sub.casefold(), 'pdfs', 'pdf'):
            candidates.append(os.path.join(shared_root, pdf_sub, rel_norm))

    if search:
        try:
            candidates.extend(_v119ui2_registry_candidates(source, original))
        except Exception:
            pass

    return _unique_paths([normalize_path_text(x) for x in candidates])


# Sobrescribe el resolver anterior manteniendo la misma firma pública.
def resolve_existing_generated_path(source: Any = None, file_path: str = '', *, kind: str = 'pdf', search: bool = False) -> str:
    """Resuelve archivos/PDF generados en carpeta compartida desde cualquier PC.

    Prioridad:
    1) ruta original si existe;
    2) reconstrucción contra la carpeta compartida configurada en ESTA PC;
    3) registro de archivos generados;
    4) búsqueda por nombre solo cuando search=True, es decir, ante una acción explícita.
    """
    original = normalize_path_text(file_path)
    if not original:
        return ''
    try:
        if os.path.isfile(original):
            return original
    except Exception:
        pass

    candidates = _v119vf1_file_candidates(source, original, kind=kind, search=search)
    for cand in candidates:
        try:
            if os.path.isfile(cand):
                resolved = normalize_path_text(cand)
                if resolved != original:
                    _v119vf1_log_pdf_resolver('RESUELTO_CANDIDATO', f'original={original} | resuelto={resolved}')
                return resolved
        except Exception:
            continue

    if search:
        basename = os.path.basename(original)
        try:
            cfg_data = resolve_shared_files_config_source(source)
            roots = _v119vf1_candidate_roots(cfg_data, kind=kind)
        except Exception:
            roots = []
        for root in roots:
            found = _v119ui2_find_file_by_basename(root, basename)
            if found:
                resolved = normalize_path_text(found)
                _v119vf1_log_pdf_resolver('RESUELTO_BUSQUEDA_NOMBRE', f'original={original} | resuelto={resolved}')
                return resolved
        _v119vf1_log_pdf_resolver('NO_RESUELTO', f'original={original} | roots={roots} | candidates={candidates[:12]}')

    return original
# === FIN PRO_20 FIX V119VF1 ===


def generated_path_exists(source: Any = None, file_path: str = '', *, kind: str = 'pdf', search: bool = False) -> bool:
    resolved = resolve_existing_generated_path(source, file_path, kind=kind, search=search)
    try:
        return bool(resolved) and os.path.isfile(resolved)
    except Exception:
        return False


def register_generated_file(
    source: Any = None,
    *,
    file_path: str,
    kind: str = 'pdf',
    tipo_documento: str = '',
    tipo_carpeta: str = 'ARCHIVOS',
    coleccion_origen: str = '',
    entidad: str = '',
    entidad_tipo: str = '',
    fecha_documento: str = '',
    numero_documento: str = '',
    usar_entidad: bool = True,
    usar_fecha: bool = True,
    subfolders: list[str] | None = None,
    metadata_extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    path = normalize_path_text(file_path)
    if not path:
        return {'ok': False, 'error': 'Ruta vacía'}

    stats = _generated_file_stats(path)
    cfg_data = resolve_shared_files_config_source(source)
    shared_paths = build_shared_paths(cfg_data)
    shared_root = normalize_path_text(shared_paths.get('shared_root') or '')
    kind_root = normalize_path_text(shared_files_root_for(source, kind=kind) or '')
    metadata_root = _build_metadata_root(source)
    is_under_shared = _path_inside(shared_root, path)
    rel_shared = _safe_relpath(path, shared_root) if is_under_shared else ''
    rel_kind = _safe_relpath(path, kind_root) if kind_root and _path_inside(kind_root, path) else ''
    actor = _generated_actor_snapshot(source)
    now_iso = _generated_now_iso()

    metadata_folder = build_generated_metadata_folder(
        source,
        tipo=tipo_carpeta or tipo_documento or 'ARCHIVOS',
        entidad=entidad,
        fecha=fecha_documento,
        usar_entidad=usar_entidad,
        usar_fecha=usar_fecha,
        subfolders=subfolders,
        create=True,
    )
    meta_stem = stats.get('stem') or os.path.basename(path) or 'archivo'
    metadata_path = normalize_path_text(os.path.join(metadata_folder, f'{meta_stem}.meta.json'))
    metadata_rel = _safe_relpath(metadata_path, metadata_root) if metadata_root and _path_inside(metadata_root, metadata_path) else ''

    record = {
        'id': 0,
        'file_key': _record_file_key(path),
        'kind': str(kind or 'pdf').strip().lower() or 'pdf',
        'tipo_documento': str(tipo_documento or '').strip(),
        'tipo_carpeta': str(tipo_carpeta or '').strip() or str(tipo_documento or 'ARCHIVOS').strip() or 'ARCHIVOS',
        'coleccion_origen': str(coleccion_origen or '').strip(),
        'entidad': str(entidad or '').strip(),
        'entidad_tipo': str(entidad_tipo or '').strip(),
        'fecha_documento': str(fecha_documento or '').strip(),
        'numero_documento': str(numero_documento or '').strip(),
        'ruta_absoluta': path,
        'ruta_relativa_compartida': rel_shared,
        'ruta_relativa_tipo': rel_kind,
        'metadata_path': metadata_path,
        'metadata_relativa': metadata_rel,
        'compartido': bool(is_under_shared),
        'shared_root': shared_root,
        'metadata_root': metadata_root,
        'filename': stats.get('filename') or '',
        'extension': stats.get('extension') or '',
        'size_bytes': int(stats.get('size_bytes') or 0),
        'modified_at': stats.get('modified_at') or '',
        'exists': bool(stats.get('exists')),
        'registrado_at': now_iso,
        'actualizado_at': now_iso,
        'backend_mode': _generated_backend_mode(source),
        'actor': actor,
        'host': actor.get('host') or '',
        'metadata_extra': copy.deepcopy(dict(metadata_extra or {})),
    }

    metadata_payload = {
        'record': copy.deepcopy(record),
        'shared_config': exportable_shared_files_config(cfg_data),
        'paths': shared_paths,
    }
    try:
        os.makedirs(os.path.dirname(metadata_path), exist_ok=True)
        with open(metadata_path, 'w', encoding='utf-8') as fh:
            json.dump(metadata_payload, fh, ensure_ascii=False, indent=2)
    except Exception as exc:
        record['metadata_write_error'] = f'{type(exc).__name__}: {exc}'

    payload = load_generated_files_registry(source)
    items = list(payload.get('items') or [])
    existing = None
    for item in items:
        if str(item.get('file_key') or '') == record['file_key']:
            existing = item
            break
    if existing is None:
        next_id = int((payload.get('_meta') or {}).get('next_id') or 1)
        record['id'] = next_id
        record['generaciones'] = 1
        items.append(record)
        payload.setdefault('_meta', {})['next_id'] = next_id + 1
    else:
        record['id'] = int(existing.get('id') or 0)
        record['registrado_at'] = str(existing.get('registrado_at') or now_iso)
        record['generaciones'] = int(existing.get('generaciones') or 0) + 1
        idx = items.index(existing)
        items[idx] = record

    payload['items'] = items
    payload.setdefault('_meta', {})['last_registered_at'] = now_iso
    payload['_meta']['last_file_key'] = record['file_key']
    save_generated_files_registry(source, payload)
    return {'ok': True, 'record': record, 'metadata_path': metadata_path, 'payload': payload}


def format_generated_files_registry_summary(payload: dict[str, Any] | None, limit: int = 40) -> str:
    data = ensure_generated_files_registry_shape(payload)
    items = list(data.get('items') or [])
    items_sorted = sorted(items, key=lambda x: (str(x.get('actualizado_at') or ''), int(x.get('id') or 0)), reverse=True)
    total = len(items_sorted)
    by_tipo: dict[str, int] = {}
    shared_count = 0
    for item in items_sorted:
        tipo = str(item.get('tipo_documento') or item.get('tipo_carpeta') or 'ARCHIVOS').strip() or 'ARCHIVOS'
        by_tipo[tipo] = by_tipo.get(tipo, 0) + 1
        if item.get('compartido'):
            shared_count += 1
    lines = [
        'PRO_14 Paso 14D - Registro y visualización común de archivos generados y metadatos',
        '',
        f'- Registros totales: {total}',
        f'- Archivos compartidos: {shared_count}',
        f'- Archivos locales / fallback: {max(0, total - shared_count)}',
        f"- Último registro: {str((data.get('_meta') or {}).get('last_registered_at') or '(sin datos)')}",
    ]
    if by_tipo:
        lines.extend(['', 'Conteo por tipo:'])
        for tipo, count in sorted(by_tipo.items(), key=lambda kv: (kv[0].lower(), kv[1])):
            lines.append(f'- {tipo}: {count}')
    lines.extend(['', f'Últimos {min(limit, total)} registros:'])
    if not items_sorted:
        lines.append('- (sin registros)')
    else:
        for item in items_sorted[:max(1, int(limit))]:
            lines.append(
                f"- #{int(item.get('id') or 0)} | {str(item.get('tipo_documento') or item.get('tipo_carpeta') or 'ARCHIVOS')} | "
                f"{str(item.get('entidad') or '-')} | {str(item.get('filename') or '-')} | "
                f"{str(item.get('actualizado_at') or '-')} | {'Compartido' if item.get('compartido') else 'Local'}"
            )
            lines.append(f"  Ruta: {str(item.get('ruta_absoluta') or '-')}")
            if item.get('metadata_path'):
                lines.append(f"  Metadato: {str(item.get('metadata_path') or '-')}")
    return '\n'.join(lines)
