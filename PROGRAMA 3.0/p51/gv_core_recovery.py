# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

from gv_core_backup import build_backup_include_paths
from gv_core_config import APP_DIR, BASE_DIR, CARPETA_BACKUPS, ARCHIVO_AFIP_CFG
from gv_core_packaging import APP_NAME, collect_application_files, current_release_info

RECOVERY_RELEASE_ID = 'PRO_10_PASO10F_V87'
RECOVERY_TITLE = 'PRO_10 Paso 10F - cierre técnico de versión madura'
RECOVERY_BASE_ZIP = 'PRO_10_PASO10E_endurecimiento_errores_v86.zip'

EXCLUDE_DATA_DIRS = {
    '__pycache__', '.venv', 'venv', '.git', '.pytest_cache',
    'BACKUPS', 'ACTUALIZACIONES', 'DISTRIBUCION',
}
EXCLUDE_DATA_EXTS = {'.py', '.pyc', '.pyo'}


def _now_stamp() -> str:
    return datetime.now().strftime('%Y%m%d_%H%M%S')


def _safe_rel(path: str | Path) -> str:
    return str(path).replace('\\', '/').strip('./')


def _ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def _load_afip_cfg(base_dir: str = BASE_DIR) -> dict:
    cfg_path = os.path.join(base_dir, os.path.basename(ARCHIVO_AFIP_CFG))
    try:
        if os.path.exists(cfg_path):
            with open(cfg_path, 'r', encoding='utf-8') as fh:
                data = json.load(fh)
                return data if isinstance(data, dict) else {}
    except Exception:
        pass
    return {}


def _collect_data_files(base_dir: str = BASE_DIR) -> list[str]:
    base_dir = os.path.abspath(base_dir)
    # Intenta copiar certificados externos dentro de AFIP_CERTS para que queden incluidos.
    try:
        build_backup_include_paths(base_dir, afip_cfg=_load_afip_cfg(base_dir))
    except Exception:
        pass

    files: list[str] = []
    if not os.path.isdir(base_dir):
        return files
    for root, dirs, filenames in os.walk(base_dir):
        rel_root = os.path.relpath(root, base_dir)
        rel_root = '' if rel_root == '.' else _safe_rel(rel_root)
        dirs[:] = [d for d in dirs if d not in EXCLUDE_DATA_DIRS]
        for filename in filenames:
            ext = os.path.splitext(filename)[1].lower()
            if ext in EXCLUDE_DATA_EXTS:
                continue
            full = os.path.join(root, filename)
            rel = _safe_rel(os.path.join(rel_root, filename) if rel_root else filename)
            files.append(rel)
    return sorted(set(files))


def _build_recovery_manifest(kind: str, app_dir: str = APP_DIR, base_dir: str = BASE_DIR,
                             app_files: list[str] | None = None, data_files: list[str] | None = None) -> dict:
    info = current_release_info(app_dir=app_dir, base_dir=base_dir)
    manifest = {
        'app_name': APP_NAME,
        'release_id': info.get('release_id') or RECOVERY_RELEASE_ID,
        'title': info.get('title') or RECOVERY_TITLE,
        'base_zip': info.get('base_zip') or RECOVERY_BASE_ZIP,
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'kind': str(kind or 'backup_integral').strip().lower(),
        'app_dir': os.path.abspath(app_dir),
        'base_dir': os.path.abspath(base_dir),
        'portable': os.path.abspath(app_dir) == os.path.abspath(base_dir),
        'app_files': sorted({_safe_rel(p) for p in (app_files or []) if str(p).strip()}),
        'data_files': sorted({_safe_rel(p) for p in (data_files or []) if str(p).strip()}),
    }
    manifest['app_files_count'] = len(manifest['app_files'])
    manifest['data_files_count'] = len(manifest['data_files'])
    manifest['files_count'] = manifest['app_files_count'] + manifest['data_files_count']
    return manifest


def _write_manifest_sidecar(path: str, manifest: dict) -> str:
    sidecar = f"{os.path.splitext(path)[0]}_manifest.json"
    with open(sidecar, 'w', encoding='utf-8') as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=2)
    return sidecar


def create_integral_backup(app_dir: str = APP_DIR, base_dir: str = BASE_DIR, output_dir: str | None = None) -> dict:
    app_dir = os.path.abspath(app_dir)
    base_dir = os.path.abspath(base_dir)
    output_dir = _ensure_dir(output_dir or os.path.join(CARPETA_BACKUPS, 'INTEGRALES'))
    app_files = collect_application_files(app_dir)
    data_files = _collect_data_files(base_dir)
    manifest = _build_recovery_manifest('backup_integral', app_dir=app_dir, base_dir=base_dir, app_files=app_files, data_files=data_files)
    stamp = _now_stamp()
    zip_path = os.path.join(output_dir, f"BACKUP_INTEGRAL_{manifest['release_id']}_{stamp}.zip")
    with tempfile.TemporaryDirectory(prefix='gv_recovery_') as tmpdir:
        pkg_root = os.path.join(tmpdir, f"BACKUP_INTEGRAL_{manifest['release_id']}_{stamp}")
        os.makedirs(pkg_root, exist_ok=True)
        prog_root = os.path.join(pkg_root, 'PROGRAMA')
        data_root = os.path.join(pkg_root, 'DATOS')
        os.makedirs(prog_root, exist_ok=True)
        os.makedirs(data_root, exist_ok=True)
        for rel in app_files:
            src = os.path.join(app_dir, rel)
            dst = os.path.join(prog_root, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        for rel in data_files:
            src = os.path.join(base_dir, rel)
            if not os.path.exists(src):
                continue
            dst = os.path.join(data_root, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        with open(os.path.join(pkg_root, 'recovery_manifest.json'), 'w', encoding='utf-8') as fh:
            json.dump(manifest, fh, ensure_ascii=False, indent=2)
        with open(os.path.join(pkg_root, 'LEEME_RECUPERACION.txt'), 'w', encoding='utf-8') as fh:
            fh.write(
                'GESTION VARITAMBO - BACKUP INTEGRAL\n'
                '===================================\n\n'
                'Este paquete contiene:\n'
                '- Archivos del programa bajo PROGRAMA/\n'
                '- Datos y documentos operativos bajo DATOS/\n\n'
                'Uso sugerido:\n'
                '1) Conservar este ZIP en un lugar seguro.\n'
                '2) Para rollback de versión, usar Datos > Aplicar rollback ZIP...\n'
                '3) Para recuperar datos, extraer manualmente la carpeta DATOS si fuera necesario.\n'
            )
        with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            for root, _, filenames in os.walk(pkg_root):
                for filename in filenames:
                    full = os.path.join(root, filename)
                    arc = os.path.relpath(full, tmpdir)
                    zf.write(full, arc)
    sidecar = _write_manifest_sidecar(zip_path, manifest)
    return {
        'ok': True,
        'zip_path': os.path.abspath(zip_path),
        'manifest_path': os.path.abspath(sidecar),
        'release_id': manifest['release_id'],
        'app_files_count': manifest['app_files_count'],
        'data_files_count': manifest['data_files_count'],
    }


def create_version_rollback_point(app_dir: str = APP_DIR, base_dir: str = BASE_DIR, output_dir: str | None = None) -> dict:
    app_dir = os.path.abspath(app_dir)
    base_dir = os.path.abspath(base_dir)
    output_dir = _ensure_dir(output_dir or os.path.join(CARPETA_BACKUPS, 'ROLLBACK_VERSION'))
    app_files = collect_application_files(app_dir)
    manifest = _build_recovery_manifest('rollback_version', app_dir=app_dir, base_dir=base_dir, app_files=app_files, data_files=[])
    stamp = _now_stamp()
    zip_path = os.path.join(output_dir, f"ROLLBACK_VERSION_{manifest['release_id']}_{stamp}.zip")
    with tempfile.TemporaryDirectory(prefix='gv_rollback_') as tmpdir:
        pkg_root = os.path.join(tmpdir, f"ROLLBACK_VERSION_{manifest['release_id']}_{stamp}")
        os.makedirs(pkg_root, exist_ok=True)
        prog_root = os.path.join(pkg_root, 'PROGRAMA')
        os.makedirs(prog_root, exist_ok=True)
        for rel in app_files:
            src = os.path.join(app_dir, rel)
            dst = os.path.join(prog_root, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        with open(os.path.join(pkg_root, 'recovery_manifest.json'), 'w', encoding='utf-8') as fh:
            json.dump(manifest, fh, ensure_ascii=False, indent=2)
        with open(os.path.join(pkg_root, 'LEEME_ROLLBACK_VERSION.txt'), 'w', encoding='utf-8') as fh:
            fh.write(
                'GESTION VARITAMBO - PUNTO DE ROLLBACK\n'
                '=====================================\n\n'
                'Este ZIP guarda los archivos actuales del programa.\n'
                'Se aplica desde el menú Datos > Aplicar rollback ZIP...\n'
                'Antes de restaurar, el sistema crea un backup previo automático.\n'
            )
        with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            for root, _, filenames in os.walk(pkg_root):
                for filename in filenames:
                    full = os.path.join(root, filename)
                    arc = os.path.relpath(full, tmpdir)
                    zf.write(full, arc)
    sidecar = _write_manifest_sidecar(zip_path, manifest)
    return {
        'ok': True,
        'zip_path': os.path.abspath(zip_path),
        'manifest_path': os.path.abspath(sidecar),
        'release_id': manifest['release_id'],
        'files_count': manifest['app_files_count'],
    }


def _find_recovery_manifest_in_zip(zf: zipfile.ZipFile) -> tuple[str, dict]:
    candidates = [name for name in zf.namelist() if name.lower().endswith('recovery_manifest.json') or 'manifest' in name.lower()]
    if not candidates:
        raise RuntimeError('El ZIP no contiene un manifiesto de recuperación válido.')
    name = sorted(candidates, key=lambda s: (0 if s.lower().endswith('recovery_manifest.json') else 1, s))[0]
    with zf.open(name) as fh:
        data = json.loads(fh.read().decode('utf-8'))
    if not isinstance(data, dict):
        raise RuntimeError('El manifiesto de recuperación es inválido.')
    return name, data


def _match_zip_member(names: set[str], rel: str, prefixes: list[str], roots: list[str]) -> str | None:
    rel = _safe_rel(rel)
    candidates: list[str] = []
    for prefix in prefixes:
        for root in roots:
            if prefix and root:
                candidates.append(f'{prefix}/{root}/{rel}')
            elif prefix:
                candidates.append(f'{prefix}/{rel}')
            elif root:
                candidates.append(f'{root}/{rel}')
            else:
                candidates.append(rel)
    seen = set()
    for cand in candidates:
        cand = _safe_rel(cand)
        if cand in seen:
            continue
        seen.add(cand)
        if cand in names:
            return cand
    return None


def _write_release_marker_from_manifest(app_dir: str, manifest: dict) -> str:
    marker = os.path.join(app_dir, 'gv_release_info.json')
    data = dict(manifest or {})
    data['written_at'] = datetime.now().isoformat(timespec='seconds')
    with open(marker, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return marker


def apply_version_rollback(source_path: str, app_dir: str = APP_DIR, base_dir: str = BASE_DIR) -> dict:
    if not source_path or not os.path.exists(source_path):
        raise FileNotFoundError('No existe el origen indicado para rollback.')
    app_dir = os.path.abspath(app_dir)
    base_dir = os.path.abspath(base_dir)
    pre_dir = _ensure_dir(os.path.join(CARPETA_BACKUPS, 'PRE_ROLLBACK', f'BACKUP_PRE_ROLLBACK_{_now_stamp()}'))
    updated: list[str] = []
    created: list[str] = []
    skipped: list[str] = []
    manifest: dict = {}
    manifest_name = ''

    if os.path.isdir(source_path):
        manifest = {
            'app_name': APP_NAME,
            'release_id': 'BACKUP_CARPETA',
            'kind': 'rollback_folder',
            'app_files': [],
            'data_files': [],
        }
        source_root = os.path.abspath(source_path)
        files: list[str] = []
        for root, dirs, filenames in os.walk(source_root):
            dirs[:] = [d for d in dirs if d not in {'__pycache__', '.venv', 'venv', '.git', '.pytest_cache'}]
            rel_root = os.path.relpath(root, source_root)
            rel_root = '' if rel_root == '.' else _safe_rel(rel_root)
            for filename in filenames:
                rel = _safe_rel(os.path.join(rel_root, filename) if rel_root else filename)
                files.append(rel)
        manifest['app_files'] = sorted(files)
        for rel in manifest['app_files']:
            src = os.path.join(source_root, rel)
            dst = os.path.join(app_dir, rel)
            if os.path.exists(dst):
                bkp = os.path.join(pre_dir, rel)
                os.makedirs(os.path.dirname(bkp), exist_ok=True)
                shutil.copy2(dst, bkp)
                updated.append(rel)
            else:
                created.append(rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        marker = _write_release_marker_from_manifest(app_dir, manifest)
        return {
            'ok': True,
            'source_path': os.path.abspath(source_path),
            'release_id': manifest.get('release_id', ''),
            'updated': updated,
            'created': created,
            'skipped': skipped,
            'backup_dir': pre_dir,
            'marker_path': marker,
            'manifest_name': manifest_name,
        }

    with zipfile.ZipFile(source_path, 'r') as zf:
        manifest_name, manifest = _find_recovery_manifest_in_zip(zf)
        if str(manifest.get('app_name', '')).strip() != APP_NAME:
            raise RuntimeError('El archivo no corresponde a este programa.')
        files = [str(p).strip().replace('\\', '/') for p in (manifest.get('app_files') or manifest.get('files') or []) if str(p).strip()]
        if not files:
            raise RuntimeError('El manifiesto no contiene archivos de programa para rollback.')
        names = set(_safe_rel(name) for name in zf.namelist())
        first_parts = {name.split('/', 1)[0] for name in names if '/' in name}
        prefixes = sorted(first_parts)
        prefixes.append('')
        roots = ['PROGRAMA', 'programa', '']
        for rel in files:
            rel = _safe_rel(rel)
            member = _match_zip_member(names, rel, prefixes, roots)
            if not member:
                skipped.append(rel)
                continue
            dst = os.path.join(app_dir, rel)
            if os.path.exists(dst):
                bkp = os.path.join(pre_dir, rel)
                os.makedirs(os.path.dirname(bkp), exist_ok=True)
                shutil.copy2(dst, bkp)
                updated.append(rel)
            else:
                created.append(rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with zf.open(member) as src, open(dst, 'wb') as out:
                shutil.copyfileobj(src, out)
    marker = _write_release_marker_from_manifest(app_dir, manifest)
    return {
        'ok': True,
        'source_path': os.path.abspath(source_path),
        'release_id': str(manifest.get('release_id', '') or '').strip(),
        'updated': updated,
        'created': created,
        'skipped': skipped,
        'backup_dir': pre_dir,
        'marker_path': marker,
        'manifest_name': manifest_name,
    }


def list_recovery_assets(base_dir: str = BASE_DIR) -> dict:
    base_dir = os.path.abspath(base_dir)
    backups_root = os.path.join(base_dir, 'BACKUPS')
    assets = {
        'integrales': [],
        'rollback_version': [],
        'pre_update_dirs': [],
        'pre_rollback_dirs': [],
    }
    for key, folder in (
        ('integrales', os.path.join(backups_root, 'INTEGRALES')),
        ('rollback_version', os.path.join(backups_root, 'ROLLBACK_VERSION')),
    ):
        if os.path.isdir(folder):
            rows = []
            for name in os.listdir(folder):
                path = os.path.join(folder, name)
                if os.path.isfile(path):
                    rows.append({
                        'name': name,
                        'path': os.path.abspath(path),
                        'size': os.path.getsize(path),
                        'mtime': datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec='seconds'),
                    })
            assets[key] = sorted(rows, key=lambda d: (d.get('mtime', ''), d.get('name', '')), reverse=True)
    for key, folder in (
        ('pre_update_dirs', os.path.join(base_dir, 'ACTUALIZACIONES')),
        ('pre_rollback_dirs', os.path.join(backups_root, 'PRE_ROLLBACK')),
    ):
        rows = []
        if os.path.isdir(folder):
            for name in os.listdir(folder):
                path = os.path.join(folder, name)
                if os.path.isdir(path) and (name.startswith('BACKUP_PRE_UPDATE_') or name.startswith('BACKUP_PRE_ROLLBACK_')):
                    rows.append({
                        'name': name,
                        'path': os.path.abspath(path),
                        'mtime': datetime.fromtimestamp(os.path.getmtime(path)).isoformat(timespec='seconds'),
                    })
        assets[key] = sorted(rows, key=lambda d: (d.get('mtime', ''), d.get('name', '')), reverse=True)
    return assets


def format_recovery_report(app_dir: str = APP_DIR, base_dir: str = BASE_DIR) -> str:
    info = current_release_info(app_dir=app_dir, base_dir=base_dir)
    assets = list_recovery_assets(base_dir=base_dir)
    lines = [
        'RECUPERACION, BACKUP Y ROLLBACK DE VERSION',
        '=' * 60,
        f"Programa: {info.get('app_name', APP_NAME)}",
        f"Versión técnica actual: {info.get('release_id', '')}",
        f"Título: {info.get('title', '')}",
        f"Base previa: {info.get('base_zip', '')}",
        f"Carpeta del programa: {os.path.abspath(app_dir)}",
        f"Carpeta de datos: {os.path.abspath(base_dir)}",
        '',
        'Funciones disponibles:',
        '- Crear backup integral del programa + datos operativos.',
        '- Crear punto de rollback solo de versión.',
        '- Aplicar rollback desde ZIP.',
        '- Restaurar versión desde carpeta de backup previa.',
        '- Antes de rollback se genera BACKUP_PRE_ROLLBACK automático.',
        '',
        'Ubicaciones:',
        f"- Backups integrales: {os.path.join(base_dir, 'BACKUPS', 'INTEGRALES')}",
        f"- Rollback versión: {os.path.join(base_dir, 'BACKUPS', 'ROLLBACK_VERSION')}",
        f"- Backups pre-rollback: {os.path.join(base_dir, 'BACKUPS', 'PRE_ROLLBACK')}",
        f"- Backups pre-update: {os.path.join(base_dir, 'ACTUALIZACIONES')}",
    ]
    labels = [
        ('Backups integrales recientes', assets.get('integrales') or []),
        ('Puntos de rollback recientes', assets.get('rollback_version') or []),
        ('Carpetas pre-update recientes', assets.get('pre_update_dirs') or []),
        ('Carpetas pre-rollback recientes', assets.get('pre_rollback_dirs') or []),
    ]
    for title, rows in labels:
        lines.extend(['', title + ':'])
        if not rows:
            lines.append('- Sin registros')
            continue
        for row in rows[:8]:
            extra = ''
            if row.get('size') is not None:
                extra = f" | {int(row.get('size', 0) or 0):,} bytes".replace(',', '.')
            lines.append(f"- {row.get('name', '')} | {row.get('mtime', '')}{extra}")
    return '\n'.join(lines)
