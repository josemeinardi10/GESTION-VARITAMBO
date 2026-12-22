# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import shutil
import zipfile
from datetime import datetime


def build_backup_include_paths(base_dir: str, afip_cfg: dict | None = None) -> list[str]:
    include_dirs = [
        'CLIENTES', 'CHEQUES', 'PROVEEDORES', 'RESUMENES DE CUENTA', 'RECIBOS',
        'FACTURAS', 'CAJA', 'COMPRAS', 'LOGS', 'LISTAS', 'LISTAS_PRECIOS', 'AFIP_CERTS',
    ]
    include_ext = {'.json', '.xlsx', '.pdf', '.png', '.jpg', '.jpeg', '.txt'}
    paths: list[str] = []

    for d in include_dirs:
        p = os.path.join(base_dir, d)
        if os.path.isdir(p):
            paths.append(p)

    if os.path.isdir(base_dir):
        for fn in os.listdir(base_dir):
            p = os.path.join(base_dir, fn)
            if not os.path.isfile(p):
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext in include_ext and fn.lower() not in ('run_log.txt',):
                paths.append(p)

    try:
        cfg = afip_cfg or {}
        cert = (cfg.get('cert_path') or '').strip()
        key = (cfg.get('key_path') or '').strip()
        extra_dir = os.path.join(base_dir, 'AFIP_CERTS')
        os.makedirs(extra_dir, exist_ok=True)
        copied = False
        if cert and os.path.exists(cert):
            dst = os.path.join(extra_dir, os.path.basename(cert))
            if os.path.abspath(cert) != os.path.abspath(dst):
                shutil.copy2(cert, dst)
            copied = True
        if key and os.path.exists(key):
            dst = os.path.join(extra_dir, os.path.basename(key))
            if os.path.abspath(key) != os.path.abspath(dst):
                shutil.copy2(key, dst)
            copied = True
        if copied and os.path.isdir(extra_dir):
            paths.append(extra_dir)
    except Exception:
        pass

    return paths


def create_backup_zip(base_dir: str, backup_dir: str, afip_cfg: dict | None = None, output_path: str | None = None,
                      exclude_code: bool = True) -> str:
    os.makedirs(backup_dir, exist_ok=True)
    ruta = output_path or os.path.join(backup_dir, f"BACKUP_GESTOR_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip")
    paths = build_backup_include_paths(base_dir, afip_cfg)
    with zipfile.ZipFile(ruta, 'w', compression=zipfile.ZIP_DEFLATED) as z:
        for p in paths:
            if os.path.isdir(p):
                for root, dirs, files in os.walk(p):
                    dirs[:] = [d for d in dirs if d.lower() not in ('venv', '.venv', '__pycache__', 'afip_cache', 'backups')]
                    for f in files:
                        if exclude_code and (f.endswith('.py') or f.endswith('.bat')):
                            continue
                        full = os.path.join(root, f)
                        arc = os.path.relpath(full, base_dir)
                        z.write(full, arc)
            else:
                if exclude_code and (p.endswith('.py') or p.endswith('.bat')):
                    continue
                arc = os.path.relpath(p, base_dir)
                z.write(p, arc)
    return ruta


def generate_base_pro_report(base_dir: str, app_dir: str, backup_dir: str, logs_dir: str, stats: dict,
                             version_name: str = 'BASE_PRO_01') -> str:
    os.makedirs(base_dir, exist_ok=True)
    ruta = os.path.join(base_dir, f"{version_name}_ESTADO_TECNICO.txt")
    lineas = [
        'GESTOR COMERCIAL - VARITAMBO',
        f'{version_name} - INFORME TÉCNICO',
        '=' * 60,
        f"Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        f'Carpeta del programa: {app_dir}',
        f'Carpeta de datos: {base_dir}',
        f'Carpeta de backups: {backup_dir}',
        f'Carpeta de logs: {logs_dir}',
        '',
        'MÓDULOS BASE ACTIVOS',
        '- Clientes',
        '- Proveedores',
        '- Compras',
        '- Resúmenes de cuenta',
        '- Recibos',
        '- Facturación',
        '- Caja',
        '- Cheques',
        '- Presupuestos / Factura proforma',
        '',
        'CONTEOS ACTUALES',
        f"Listas cargadas: {int(stats.get('listas', 0) or 0)}",
        f"Clientes: {int(stats.get('clientes', 0) or 0)}",
        f"Proveedores: {int(stats.get('proveedores', 0) or 0)}",
        f"Compras: {int(stats.get('compras', 0) or 0)}",
        f"Movimientos de caja: {int(stats.get('caja', 0) or 0)}",
        f"Ítems de cuenta corriente: {int(stats.get('res_items', 0) or 0)}",
        f"Resúmenes emitidos: {int(stats.get('res_stmts', 0) or 0)}",
        f"Recibos cargados: {int(stats.get('recibos', 0) or 0)}",
        f"Facturas registradas: {int(stats.get('facturas', 0) or 0)}",
        '',
        'ESTADO BASE_PRO_01',
        '- Motor de saldo centralizado para resúmenes / recibos.',
        '- Facturación con logs y fallback de PDF.',
        '- Backup manual disponible desde Archivo.',
        '- Informe técnico generado automáticamente bajo demanda.',
        '',
        'PENDIENTE PARA ETAPAS SIGUIENTES',
        '- Modularización del archivo único.',
        '- Base de datos profesional.',
        '- Multiusuario, permisos y auditoría.',
        '- Reportes gerenciales, stock y costos.',
        '',
    ]
    with open(ruta, 'w', encoding='utf-8', errors='ignore') as f:
        f.write('\n'.join(lineas))
    return ruta
