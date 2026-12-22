# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg


def _timestamp() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _check_dir_writable(path: str) -> tuple[bool, str]:
    try:
        os.makedirs(path, exist_ok=True)
        fd, tmp = tempfile.mkstemp(prefix='gv_write_', suffix='.tmp', dir=path)
        os.close(fd)
        with open(tmp, 'w', encoding='utf-8') as fh:
            fh.write('ok')
        os.remove(tmp)
        return True, 'OK'
    except Exception as exc:
        return False, f'{type(exc).__name__}: {exc}'


def _check_file_readable(path: str) -> tuple[bool, str]:
    try:
        if not os.path.exists(path):
            return False, 'No existe'
        with open(path, 'r', encoding='utf-8') as fh:
            fh.read(1)
        return True, 'OK'
    except Exception as exc:
        return False, f'{type(exc).__name__}: {exc}'


def _append_check(checks: list[dict[str, Any]], name: str, ok: bool, severity: str, detail: str) -> None:
    checks.append({
        'name': str(name or ''),
        'ok': bool(ok),
        'severity': str(severity or 'INFO').upper(),
        'detail': str(detail or ''),
    })


def build_deployment_report(data_backend=None) -> dict[str, Any]:
    checks: list[dict[str, Any]] = []
    warnings: list[str] = []
    critical: list[str] = []
    status: dict[str, Any] = {}
    health: dict[str, Any] = {}
    backend_conn: dict[str, Any] = {}
    multi_pc: dict[str, Any] = {}

    _append_check(checks, 'Carpeta del programa', os.path.isdir(cfg.APP_DIR), 'INFO', cfg.APP_DIR)

    ok_base, msg_base = _check_dir_writable(cfg.BASE_DIR)
    _append_check(checks, 'Carpeta de datos', ok_base, 'CRITICAL' if not ok_base else 'INFO', f'{cfg.BASE_DIR} | {msg_base}')
    if not ok_base:
        critical.append(f'La carpeta de datos no es escribible: {cfg.BASE_DIR} | {msg_base}')

    ok_logs, msg_logs = _check_dir_writable(cfg.CARPETA_LOGS)
    _append_check(checks, 'Carpeta de logs', ok_logs, 'WARN' if not ok_logs else 'INFO', f'{cfg.CARPETA_LOGS} | {msg_logs}')
    if not ok_logs:
        warnings.append(f'No se pudo validar escritura en LOGS: {msg_logs}')

    ok_backups, msg_backups = _check_dir_writable(cfg.CARPETA_BACKUPS)
    _append_check(checks, 'Carpeta de backups', ok_backups, 'WARN' if not ok_backups else 'INFO', f'{cfg.CARPETA_BACKUPS} | {msg_backups}')
    if not ok_backups:
        warnings.append(f'No se pudo validar escritura en BACKUPS: {msg_backups}')

    config_path = ''
    if data_backend is not None:
        try:
            status = data_backend.status()
        except Exception as exc:
            status = {'runtime_error': f'{type(exc).__name__}: {exc}'}
            critical.append(f'No se pudo leer el estado del backend: {type(exc).__name__}: {exc}')
        config_path = str(status.get('config_path') or getattr(data_backend, 'config_path', '') or '')
        ok_cfg, msg_cfg = _check_file_readable(config_path)
        _append_check(checks, 'Config backend', ok_cfg, 'CRITICAL' if not ok_cfg else 'INFO', f'{config_path} | {msg_cfg}')
        if not ok_cfg:
            critical.append(f'No se puede leer la configuración del backend: {config_path} | {msg_cfg}')

        configured_mode = str(status.get('configured_mode') or '').strip().lower()
        active_mode = str(status.get('mode') or '').strip().lower()
        driver = str(status.get('postgres_driver') or '').strip()
        runtime_error = str(status.get('runtime_error') or '').strip()

        try:
            from gv_data_backend import analyze_multi_pc_target
            multi_pc = analyze_multi_pc_target(getattr(data_backend, 'config', None))
        except Exception as exc:
            multi_pc = {'warnings': [f'{type(exc).__name__}: {exc}'], 'recommendations': [], 'summary': 'No disponible', 'host_multi_pc_ok': False}

        if configured_mode == 'postgres':
            _append_check(checks, 'Driver PostgreSQL', bool(driver), 'CRITICAL' if not driver else 'INFO', driver or 'No instalado')
            if not driver:
                critical.append('El backend está configurado en PostgreSQL pero no hay driver psycopg/psycopg2 instalado.')
            try:
                from gv_data_backend import test_postgres_connection
                ok_conn, msg_conn = test_postgres_connection(getattr(data_backend, 'config', None))
            except Exception as exc:
                ok_conn, msg_conn = False, f'{type(exc).__name__}: {exc}'
            backend_conn = {'ok': bool(ok_conn), 'message': str(msg_conn or '')}
            _append_check(checks, 'Conexión PostgreSQL', ok_conn, 'CRITICAL' if not ok_conn else 'INFO', msg_conn)
            if not ok_conn:
                critical.append(f'No se pudo conectar a PostgreSQL: {msg_conn}')
            try:
                from gv_data_backend import probe_postgres_endpoint
                tcp_probe = probe_postgres_endpoint(getattr(data_backend, 'config', None), timeout_seconds=2.5)
            except Exception as exc:
                tcp_probe = {'ok': False, 'message': f'{type(exc).__name__}: {exc}'}
            _append_check(
                checks,
                'Alcance TCP PostgreSQL',
                bool(tcp_probe.get('ok')),
                'CRITICAL' if not tcp_probe.get('ok') else 'INFO',
                str(tcp_probe.get('message') or ''),
            )
            if not tcp_probe.get('ok'):
                critical.append(f'No hay alcance TCP al servidor PostgreSQL: {tcp_probe.get("message") or "sin detalle"}')
            fallback_ok = active_mode == 'postgres' and not runtime_error
            _append_check(
                checks,
                'Modo activo PostgreSQL',
                fallback_ok,
                'CRITICAL' if not fallback_ok else 'INFO',
                f'Configurado={configured_mode or "-"} | Activo={active_mode or "-"} | Runtime={runtime_error or "(sin error)"}',
            )
            if not fallback_ok:
                critical.append(
                    'El sistema está configurado para PostgreSQL pero arrancó en otro modo o con error runtime. '
                    'Se bloquea el login para evitar trabajar sobre un origen de datos distinto al esperado.'
                )
        else:
            _append_check(checks, 'Modo backend activo', True, 'INFO', f'Configurado={configured_mode or "local_json"} | Activo={active_mode or "local_json"}')
            if runtime_error:
                warnings.append(f'Hay un error runtime del backend aunque el sistema quedó operativo: {runtime_error}')
                _append_check(checks, 'Runtime backend', False, 'WARN', runtime_error)

        if configured_mode == 'postgres':
            host_ok = bool(multi_pc.get('host_multi_pc_ok'))
            _append_check(checks, 'Host preparado para multi-PC', host_ok, 'WARN' if not host_ok else 'INFO', str(multi_pc.get('summary') or ''))
            if not host_ok:
                for item in list(multi_pc.get('warnings') or []):
                    if item not in warnings:
                        warnings.append(item)
            for item in list(multi_pc.get('recommendations') or []):
                if item not in warnings:
                    warnings.append(item)

        try:
            health = data_backend.run_health_check()
        except Exception as exc:
            health = {'ok': False, 'warnings': [f'{type(exc).__name__}: {exc}'], 'recommendations': []}
            warnings.append(f'No se pudo ejecutar el chequeo de salud del backend: {type(exc).__name__}: {exc}')
        if health:
            ok_health = bool(health.get('ok'))
            sev = 'WARN' if not ok_health else 'INFO'
            detail = 'OK' if ok_health else '; '.join(list(health.get('warnings') or [])[:4] or ['Con observaciones'])
            _append_check(checks, 'Chequeo de salud backend', ok_health, sev, detail)
            if not ok_health:
                warnings.extend([str(x) for x in (health.get('warnings') or []) if str(x).strip()])
        try:
            recovery = data_backend.recovery_status() if data_backend is not None and hasattr(data_backend, 'recovery_status') else {}
        except Exception as exc:
            recovery = {'state': 'error', 'message': f'{type(exc).__name__}: {exc}'}
        if recovery:
            state_txt = str(recovery.get('state') or '')
            ok_recovery = state_txt in {'estable', 'inicial'}
            detail = str(recovery.get('message') or state_txt or '(sin detalle)')
            _append_check(checks, 'Estado de red y recuperación', ok_recovery, 'WARN' if not ok_recovery else 'INFO', detail)
            if not ok_recovery and detail not in warnings:
                warnings.append(detail)

    report = {
        'generated_at': _timestamp(),
        'python_version': sys.version.split()[0],
        'python_executable': sys.executable,
        'app_dir': cfg.APP_DIR,
        'base_dir': cfg.BASE_DIR,
        'logs_dir': cfg.CARPETA_LOGS,
        'backups_dir': cfg.CARPETA_BACKUPS,
        'status': status,
        'health': health,
        'backend_connection': backend_conn,
        'multi_pc': multi_pc,
        'checks': checks,
        'warnings': warnings,
        'critical': critical,
        'ok': len(critical) == 0,
        'critical_count': len(critical),
        'warning_count': len(warnings),
    }
    return report


def format_deployment_report(report: dict[str, Any] | None) -> str:
    report = dict(report or {})
    lines: list[str] = []
    lines.extend([
        'GESTOR COMERCIAL - DIAGNÓSTICO DE DESPLIEGUE',
        '=' * 56,
        f"Generado: {report.get('generated_at', '')}",
        f"Resultado general: {'OK' if report.get('ok') else 'BLOQUEADO / CON OBSERVACIONES'}",
        f"Python: {report.get('python_version', '')}",
        f"Ejecutable Python: {report.get('python_executable', '')}",
        f"APP_DIR: {report.get('app_dir', '')}",
        f"BASE_DIR: {report.get('base_dir', '')}",
        '',
        'CHEQUEOS',
        '-' * 56,
    ])
    for row in report.get('checks', []) or []:
        estado = 'OK' if row.get('ok') else 'ERROR'
        severity = row.get('severity', 'INFO')
        lines.append(f"- [{severity}] {row.get('name', '')}: {estado} | {row.get('detail', '')}")
    critical = list(report.get('critical', []) or [])
    lines.extend(['', 'CRÍTICOS', '-' * 56])
    if critical:
        for item in critical:
            lines.append(f'- {item}')
    else:
        lines.append('(sin críticos)')
    warnings = list(report.get('warnings', []) or [])
    lines.extend(['', 'ADVERTENCIAS', '-' * 56])
    if warnings:
        for item in warnings:
            lines.append(f'- {item}')
    else:
        lines.append('(sin advertencias)')

    st = dict(report.get('status') or {})
    if st:
        lines.extend(['', 'BACKEND ACTIVO', '-' * 56])
        lines.append(f"Modo configurado: {st.get('configured_mode', '')}")
        lines.append(f"Modo activo: {st.get('mode', '')}")
        lines.append(f"Config: {st.get('config_path', '')}")
        lines.append(f"Driver PostgreSQL: {st.get('postgres_driver') or 'no instalado'}")
        lines.append(f"Runtime error: {st.get('runtime_error') or '(sin error)'}")
        dsn = dict(st.get('dsn_preview') or {})
        if dsn:
            lines.append('')
            lines.append('Conexión prevista:')
            for key in ('host', 'port', 'dbname', 'user', 'schema', 'sslmode'):
                if key in dsn:
                    lines.append(f"  - {key}: {dsn.get(key, '')}")

    multi_pc = dict(report.get('multi_pc') or {})
    if multi_pc:
        lines.extend(['', 'MULTI-PC / BASE CENTRAL', '-' * 56])
        lines.append(f"Resumen host: {multi_pc.get('summary', '')}")
        resolved = list(multi_pc.get('resolved_addresses') or [])
        if resolved:
            lines.append(f"IPs resueltas: {', '.join(resolved)}")
        warnings_mp = list(multi_pc.get('warnings') or [])
        for item in warnings_mp[:6]:
            lines.append(f"- Advertencia multi-PC: {item}")

    health = dict(report.get('health') or {})
    if health:
        lines.extend(['', 'CHEQUEO DE SALUD', '-' * 56])
        lines.append(f"OK: {'sí' if health.get('ok') else 'no'}")
        for item in (health.get('recommendations') or [])[:10]:
            lines.append(f"- Recomendación: {item}")

    return '\n'.join(lines).strip() + '\n'


def export_deployment_report(report: dict[str, Any] | None, output_path: str | None = None) -> str:
    if not output_path:
        output_path = os.path.join(cfg.BASE_DIR, f'diagnostico_despliegue_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt')
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as fh:
        fh.write(format_deployment_report(report))
    return output_path


def export_deployment_report_json(report: dict[str, Any] | None, output_path: str | None = None) -> str:
    if not output_path:
        output_path = os.path.join(cfg.BASE_DIR, f'diagnostico_despliegue_{datetime.now().strftime("%Y%m%d_%H%M%S")}.json')
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as fh:
        json.dump(dict(report or {}), fh, ensure_ascii=False, indent=2)
    return output_path


def backup_backend_config_file(config_path: str, keep: int = 20) -> str:
    path = str(config_path or '').strip()
    if not path or (not os.path.exists(path)):
        return ''
    target_dir = os.path.join(cfg.CARPETA_BACKUPS, 'BACKEND_CONFIG')
    os.makedirs(target_dir, exist_ok=True)
    base_name = os.path.basename(path)
    stamped = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{base_name}"
    out = os.path.join(target_dir, stamped)
    shutil.copy2(path, out)
    try:
        rows = sorted(
            [os.path.join(target_dir, name) for name in os.listdir(target_dir)],
            key=lambda p: os.path.getmtime(p),
            reverse=True,
        )
        for extra in rows[max(int(keep or 0), 1):]:
            try:
                os.remove(extra)
            except Exception:
                pass
    except Exception:
        pass
    return out
