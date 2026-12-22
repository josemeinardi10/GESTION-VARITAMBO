# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Iterable

from gv_core_config import APP_DIR, BASE_DIR

APP_RELEASE_ID = 'PRO_10_PASO10F_V87'
APP_RELEASE_TITLE = 'PRO_10 Paso 10F - cierre técnico de versión madura'
APP_BASE_ZIP = 'PRO_10_PASO10E_endurecimiento_errores_v86.zip'
APP_NAME = 'GestionVaritambo'

DATA_DIR_NAMES = {
    'CLIENTES', 'CHEQUES', 'PROVEEDORES', 'RESUMENES DE CUENTA', 'RECIBOS',
    'FACTURAS', 'CAJA', 'COMPRAS', 'LOGS', 'LISTAS', 'LISTAS_PRECIOS',
    'AFIP_CERTS', 'REPORTES', 'BACKUPS', 'ACTUALIZACIONES', 'DISTRIBUCION',
    '__pycache__', '.venv', 'venv', '.git', '.pytest_cache',
}
DATA_FILE_NAMES = {
    'clientes.json', 'listas_guardadas.json', 'resumenes_cuenta.json',
    'recibos.json', 'facturas.json', 'caja.json', 'compras.json',
    'afip_config.json', 'proveedores.json', 'cotizacion_bna.json',
    'productos.json', 'stock_movimientos.json', 'auditoria_usuarios.json', 'seguridad_operativa.json', 'archivos_generados.json', 'data_backend_config.json',
    'gv_release_info.json', 'ERROR_INICIO.txt', 'ERROR_TEMA_TTKBOOTSTRAP.txt', 'run_log.txt',
}
INCLUDE_EXTENSIONS = {
    '.py', '.txt', '.json', '.template', '.png', '.jpg', '.jpeg', '.ico',
    '.bat', '.cmd', '.md', '.spec', '.pdf',
}
INCLUDE_FILE_NAMES = {
    'gestorfacturaa_pro03_paso3d.py',
    'afip_config.template.json',
    'PORTABLE.txt',
    'logo_varitambo.png',
    'sumatrapdf.exe',
}


def _now_stamp() -> str:
    return datetime.now().strftime('%Y%m%d_%H%M%S')


def _safe_rel(path: str | Path) -> str:
    return str(path).replace('\\', '/').strip('./')


def _ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def _is_data_file(rel_path: str) -> bool:
    rel_norm = _safe_rel(rel_path)
    if not rel_norm:
        return True
    parts = [p for p in rel_norm.split('/') if p]
    if not parts:
        return True
    if any(part in DATA_DIR_NAMES for part in parts[:-1]):
        return True
    name = parts[-1]
    if name in DATA_FILE_NAMES:
        return True
    return False


def collect_application_files(app_dir: str = APP_DIR) -> list[str]:
    app_dir = os.path.abspath(app_dir)
    files: list[str] = []
    for root, dirs, filenames in os.walk(app_dir):
        rel_root = os.path.relpath(root, app_dir)
        rel_root = '' if rel_root == '.' else _safe_rel(rel_root)
        dirs[:] = [d for d in dirs if d not in DATA_DIR_NAMES]
        for filename in filenames:
            full = os.path.join(root, filename)
            rel_path = _safe_rel(os.path.join(rel_root, filename) if rel_root else filename)
            ext = os.path.splitext(filename)[1].lower()
            if _is_data_file(rel_path):
                continue
            if filename in INCLUDE_FILE_NAMES or ext in INCLUDE_EXTENSIONS:
                files.append(rel_path)
    files = sorted(set(files))
    return files


def current_release_info(app_dir: str = APP_DIR, base_dir: str = BASE_DIR) -> dict:
    files = collect_application_files(app_dir)
    return {
        'app_name': APP_NAME,
        'release_id': APP_RELEASE_ID,
        'title': APP_RELEASE_TITLE,
        'base_zip': APP_BASE_ZIP,
        'app_dir': os.path.abspath(app_dir),
        'base_dir': os.path.abspath(base_dir),
        'portable': os.path.abspath(app_dir) == os.path.abspath(base_dir),
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'files_count': len(files),
        'main_file': 'gestorfacturaa_pro03_paso3d.py',
        'files': files,
    }


def _build_manifest(package_type: str, files: Iterable[str], app_dir: str = APP_DIR, base_dir: str = BASE_DIR) -> dict:
    info = current_release_info(app_dir=app_dir, base_dir=base_dir)
    info['package_type'] = str(package_type or 'version').strip().lower()
    info['files'] = sorted({_safe_rel(p) for p in files if str(p).strip()})
    info['files_count'] = len(info['files'])
    info['manifest_file'] = f"manifest_{info['package_type']}.json"
    return info


def _launcher_bat() -> str:
    return (
        '@echo off\n'
        'cd /d "%~dp0"\n'
        'python gestorfacturaa_pro03_paso3d.py\n'
        'if errorlevel 1 pause\n'
    )


def _update_help_txt() -> str:
    return (
        'GESTION VARITAMBO - PAQUETE DE ACTUALIZACION\n'
        '==========================================\n\n'
        'Aplicacion sugerida:\n'
        '1) Abrir el programa actual.\n'
        '2) Ir a Datos > Aplicar actualizacion ZIP...\n'
        '3) Elegir este paquete ZIP.\n'
        '4) Reiniciar el programa.\n\n'
        'La actualizacion reemplaza solo archivos del programa.\n'
        'Los datos del usuario se conservan aparte.\n'
    )


def _version_help_txt() -> str:
    return (
        'GESTION VARITAMBO - PAQUETE DE VERSION\n'
        '=====================================\n\n'
        'Este paquete contiene archivos del programa listos para distribucion interna.\n'
        'No incluye los datos operativos del usuario.\n'
        'Para actualizaciones sobre una instalacion existente, use el menu\n'
        'Datos > Aplicar actualizacion ZIP...\n'
    )


def _write_release_marker(app_dir: str = APP_DIR, manifest: dict | None = None) -> str:
    marker = os.path.join(app_dir, 'gv_release_info.json')
    data = dict(manifest or current_release_info(app_dir=app_dir, base_dir=BASE_DIR))
    data['written_at'] = datetime.now().isoformat(timespec='seconds')
    with open(marker, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return marker


def create_package(package_type: str = 'version', app_dir: str = APP_DIR, base_dir: str = BASE_DIR,
                   output_dir: str | None = None) -> dict:
    app_dir = os.path.abspath(app_dir)
    base_dir = os.path.abspath(base_dir)
    package_type = str(package_type or 'version').strip().lower()
    if package_type not in {'version', 'update'}:
        raise ValueError('package_type inválido')
    files = collect_application_files(app_dir)
    if not files:
        raise RuntimeError('No se encontraron archivos del programa para empaquetar.')

    root_name = f"{APP_NAME}_{APP_RELEASE_ID}_{'version' if package_type == 'version' else 'actualizacion'}_{_now_stamp()}"
    output_dir = output_dir or _ensure_dir(os.path.join(base_dir, 'DISTRIBUCION' if package_type == 'version' else 'ACTUALIZACIONES'))
    _ensure_dir(output_dir)
    manifest = _build_manifest(package_type=package_type, files=files, app_dir=app_dir, base_dir=base_dir)

    zip_path = os.path.join(output_dir, f"{root_name}.zip")
    with tempfile.TemporaryDirectory(prefix='gv_pack_') as tmpdir:
        pkg_root = os.path.join(tmpdir, root_name)
        os.makedirs(pkg_root, exist_ok=True)
        for rel in files:
            src = os.path.join(app_dir, rel)
            dst = os.path.join(pkg_root, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
        manifest_path = os.path.join(pkg_root, manifest['manifest_file'])
        with open(manifest_path, 'w', encoding='utf-8') as fh:
            json.dump(manifest, fh, ensure_ascii=False, indent=2)
        with open(os.path.join(pkg_root, 'INICIAR_GESTION_VARITAMBO.bat'), 'w', encoding='utf-8') as fh:
            fh.write(_launcher_bat())
        txt_name = 'LEEME_ACTUALIZACION.txt' if package_type == 'update' else 'LEEME_VERSION.txt'
        txt_content = _update_help_txt() if package_type == 'update' else _version_help_txt()
        with open(os.path.join(pkg_root, txt_name), 'w', encoding='utf-8') as fh:
            fh.write(txt_content)
        with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
            for root, _, filenames in os.walk(pkg_root):
                for filename in filenames:
                    full = os.path.join(root, filename)
                    arc = os.path.relpath(full, tmpdir)
                    zf.write(full, arc)

    side_manifest = os.path.join(output_dir, f"{root_name}_manifest.json")
    with open(side_manifest, 'w', encoding='utf-8') as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=2)
    _write_release_marker(app_dir=app_dir, manifest=manifest)
    return {
        'ok': True,
        'package_type': package_type,
        'zip_path': zip_path,
        'manifest_path': side_manifest,
        'files_count': manifest['files_count'],
        'release_id': manifest['release_id'],
        'root_name': root_name,
    }


def create_version_package(app_dir: str = APP_DIR, base_dir: str = BASE_DIR, output_dir: str | None = None) -> dict:
    return create_package(package_type='version', app_dir=app_dir, base_dir=base_dir, output_dir=output_dir)


def create_update_package(app_dir: str = APP_DIR, base_dir: str = BASE_DIR, output_dir: str | None = None) -> dict:
    return create_package(package_type='update', app_dir=app_dir, base_dir=base_dir, output_dir=output_dir)


def _find_manifest_in_zip(zf: zipfile.ZipFile) -> tuple[str, dict]:
    candidates = [name for name in zf.namelist() if name.lower().endswith('manifest_version.json') or name.lower().endswith('manifest_update.json') or name.lower().endswith('manifest_actualizacion.json') or name.lower().endswith('_manifest.json')]
    if not candidates:
        candidates = [name for name in zf.namelist() if 'manifest' in name.lower() and name.lower().endswith('.json')]
    if not candidates:
        raise RuntimeError('El ZIP no contiene un manifiesto de actualización válido.')
    name = sorted(candidates)[0]
    with zf.open(name) as fh:
        data = json.loads(fh.read().decode('utf-8'))
    return name, data


def apply_update_package(zip_path: str, app_dir: str = APP_DIR, base_dir: str = BASE_DIR) -> dict:
    if not zip_path or not os.path.exists(zip_path):
        raise FileNotFoundError('No existe el ZIP indicado.')
    app_dir = os.path.abspath(app_dir)
    base_dir = os.path.abspath(base_dir)
    backup_dir = _ensure_dir(os.path.join(base_dir, 'ACTUALIZACIONES', f'BACKUP_PRE_UPDATE_{_now_stamp()}'))
    updated: list[str] = []
    created: list[str] = []
    skipped: list[str] = []
    with zipfile.ZipFile(zip_path, 'r') as zf:
        manifest_name, manifest = _find_manifest_in_zip(zf)
        if str(manifest.get('app_name', '')).strip() != APP_NAME:
            raise RuntimeError('El paquete no corresponde a este programa.')
        files = [str(p).strip().replace('\\', '/') for p in (manifest.get('files') or []) if str(p).strip()]
        if not files:
            raise RuntimeError('El manifiesto no contiene archivos para actualizar.')
        names = set(zf.namelist())
        prefixes = []
        first_parts = {name.split('/', 1)[0] for name in names if '/' in name}
        for prefix in sorted(first_parts):
            if any(f"{prefix}/{rel}" in names for rel in files):
                prefixes.append(prefix)
        prefixes.append('')

        for rel in files:
            rel = _safe_rel(rel)
            if not rel or _is_data_file(rel):
                skipped.append(rel)
                continue
            zip_member = None
            for prefix in prefixes:
                candidate = f'{prefix}/{rel}' if prefix else rel
                if candidate in names:
                    zip_member = candidate
                    break
            if not zip_member:
                skipped.append(rel)
                continue
            dst = os.path.join(app_dir, rel)
            if os.path.exists(dst):
                bkp = os.path.join(backup_dir, rel)
                os.makedirs(os.path.dirname(bkp), exist_ok=True)
                shutil.copy2(dst, bkp)
                updated.append(rel)
            else:
                created.append(rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            with zf.open(zip_member) as src, open(dst, 'wb') as out:
                shutil.copyfileobj(src, out)
        marker = _write_release_marker(app_dir=app_dir, manifest=manifest)
    return {
        'ok': True,
        'zip_path': os.path.abspath(zip_path),
        'manifest_name': manifest_name,
        'release_id': str(manifest.get('release_id', '') or '').strip(),
        'package_type': str(manifest.get('package_type', '') or '').strip(),
        'updated': updated,
        'created': created,
        'skipped': skipped,
        'backup_dir': backup_dir,
        'marker_path': marker,
    }


def format_packaging_report(info: dict | None = None) -> str:
    info = dict(info or current_release_info())
    lines = [
        'EMPAQUETADO Y ACTUALIZACION',
        '=' * 60,
        f"Programa: {info.get('app_name', APP_NAME)}",
        f"Versión técnica: {info.get('release_id', '')}",
        f"Título: {info.get('title', '')}",
        f"Base previa: {info.get('base_zip', '')}",
        f"Carpeta programa: {info.get('app_dir', '')}",
        f"Carpeta datos: {info.get('base_dir', '')}",
        f"Modo portable: {'Sí' if info.get('portable') else 'No'}",
        f"Archivos empaquetables: {int(info.get('files_count', 0) or 0)}",
        '',
        'Salidas sugeridas:',
        f"- Versión: {os.path.join(info.get('base_dir', BASE_DIR), 'DISTRIBUCION')}",
        f"- Actualizaciones: {os.path.join(info.get('base_dir', BASE_DIR), 'ACTUALIZACIONES')}",
        '',
        'Alcance:',
        '- Empaqueta archivos del programa y recursos auxiliares.',
        '- No incluye los datos operativos del usuario.',
        '- Permite aplicar un ZIP de actualización sobre la carpeta del programa.',
        '- Antes de actualizar guarda una copia previa de los archivos reemplazados.',
    ]
    files = list(info.get('files') or [])
    if files:
        lines.extend(['', 'Primeros archivos incluidos:'])
        for rel in files[:15]:
            lines.append(f'- {rel}')
        if len(files) > 15:
            lines.append(f'- ... ({len(files) - 15} más)')
    return '\n'.join(lines)
