# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import zipfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg
from gv_core_packaging import current_release_info
from gv_core_recovery import list_recovery_assets
from gv_core_error_hardening import run_error_hardening_checks
from gv_core_backend_tests import run_backend_automatic_tests
from gv_core_regression_tests import run_regression_tests

CLOSURE_RELEASE_ID = 'PRO_10_PASO10F_V87'
CLOSURE_TITLE = 'PRO_10 Paso 10F - cierre técnico de versión madura'
CLOSURE_BASE_ZIP = 'PRO_10_PASO10E_endurecimiento_errores_v86.zip'

REPORTES_CIERRE_DIR = os.path.join(cfg.BASE_DIR, 'REPORTES', 'CIERRE_TECNICO')


def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _stamp() -> str:
    return datetime.now().strftime('%Y%m%d_%H%M%S')


def run_technical_closure(app=None, *, include_live: bool = True) -> dict[str, Any]:
    release = current_release_info(cfg.APP_DIR, cfg.BASE_DIR)

    backend_tests = run_backend_automatic_tests(app=app, include_live=include_live)
    regression_tests = run_regression_tests(app=app, include_live=include_live)
    error_hardening = run_error_hardening_checks(app=app, include_backend=True)
    recovery_assets = list_recovery_assets(base_dir=cfg.BASE_DIR)

    summary = {
        'backend_tests_ok': bool(backend_tests.get('ok')),
        'backend_tests_failed': int((backend_tests.get('summary') or {}).get('failed', 0) or 0),
        'regression_ok': bool(regression_tests.get('ok')),
        'regression_failed': int((regression_tests.get('summary') or {}).get('failed', 0) or 0),
        'hardening_ok': bool(error_hardening.get('ok')),
        'hardening_issues': len(error_hardening.get('issues') or []),
        'recovery_points': {
            'integrales': len(recovery_assets.get('integrales') or []),
            'rollback_version': len(recovery_assets.get('rollback_version') or []),
            'pre_update_dirs': len(recovery_assets.get('pre_update_dirs') or []),
            'pre_rollback_dirs': len(recovery_assets.get('pre_rollback_dirs') or []),
        },
    }

    ok = (
        summary['backend_tests_ok']
        and summary['regression_ok']
        and summary['hardening_ok']
        and summary['backend_tests_failed'] == 0
        and summary['regression_failed'] == 0
    )

    return {
        'generated_at': _now_iso(),
        'step': {
            'release_id': CLOSURE_RELEASE_ID,
            'title': CLOSURE_TITLE,
            'base_zip': CLOSURE_BASE_ZIP,
        },
        'release': release,
        'include_live': bool(include_live),
        'ok': bool(ok),
        'summary': summary,
        'backend_tests': backend_tests,
        'regression_tests': regression_tests,
        'error_hardening': error_hardening,
        'recovery_assets': recovery_assets,
    }


def format_technical_closure_report(data: dict[str, Any]) -> str:
    data = dict(data or {})
    step = data.get('step') or {}
    summary = data.get('summary') or {}
    lines: list[str] = []
    lines.append('CIERRE TÉCNICO - VERSIÓN MADURA')
    lines.append('=' * 70)
    lines.append(f"Generado: {data.get('generated_at', '')}")
    lines.append(f"Release: {step.get('release_id', '')}")
    lines.append(f"Base: {step.get('base_zip', '')}")
    lines.append(f"Resultado general: {'OK' if data.get('ok') else 'CON OBSERVACIONES'}")
    lines.append('')

    lines.append('Resumen')
    lines.append('-' * 70)
    lines.append(f"Backend tests OK: {'SI' if summary.get('backend_tests_ok') else 'NO'} | fallos: {summary.get('backend_tests_failed', 0)}")
    lines.append(f"Regresión OK: {'SI' if summary.get('regression_ok') else 'NO'} | fallos: {summary.get('regression_failed', 0)}")
    lines.append(f"Endurecimiento OK: {'SI' if summary.get('hardening_ok') else 'NO'} | issues: {summary.get('hardening_issues', 0)}")
    rp = summary.get('recovery_points') or {}
    lines.append(
        "Recuperación: integrales={i} | rollback={r} | pre_update={pu} | pre_rollback={pr}".format(
            i=rp.get('integrales', 0),
            r=rp.get('rollback_version', 0),
            pu=rp.get('pre_update_dirs', 0),
            pr=rp.get('pre_rollback_dirs', 0),
        )
    )
    lines.append('')

    # Backend tests
    bt = data.get('backend_tests') or {}
    bsum = bt.get('summary') or {}
    lines.append('Pruebas automáticas backend')
    lines.append('-' * 70)
    lines.append(f"Total: {bsum.get('total', 0)} | OK: {bsum.get('passed', 0)} | Adv: {bsum.get('warnings', 0)} | Err: {bsum.get('failed', 0)}")
    if not bt.get('ok'):
        lines.append('Hay errores en pruebas backend. Revisar detalle.')
    lines.append('')

    # Regression
    rt = data.get('regression_tests') or {}
    rsum = rt.get('summary') or {}
    lines.append('Pruebas de regresión')
    lines.append('-' * 70)
    lines.append(f"Total: {rsum.get('total', 0)} | OK: {rsum.get('passed', 0)} | Adv: {rsum.get('warnings', 0)} | Err: {rsum.get('failed', 0)}")
    if not rt.get('ok'):
        lines.append('Hay errores en regresión. Revisar detalle.')
    lines.append('')

    # Hardening
    eh = data.get('error_hardening') or {}
    lines.append('Endurecimiento de errores')
    lines.append('-' * 70)
    lines.append(f"OK: {'SI' if eh.get('ok') else 'NO'}")
    issues = eh.get('issues') or []
    if issues:
        lines.append('Observaciones:')
        for item in issues[:20]:
            lines.append(f"- {item}")
    else:
        lines.append('Sin observaciones.')
    lines.append('')

    # Recovery assets
    ra = data.get('recovery_assets') or {}
    lines.append('Recuperación / backups')
    lines.append('-' * 70)
    for key, label in (
        ('integrales', 'Backups integrales'),
        ('rollback_version', 'Puntos rollback'),
        ('pre_update_dirs', 'Carpetas pre-update'),
        ('pre_rollback_dirs', 'Carpetas pre-rollback'),
    ):
        rows = ra.get(key) or []
        lines.append(f"{label}: {len(rows)}")
        for row in rows[:3]:
            lines.append(f"  - {row.get('name', '')} | {row.get('mtime', '')}")
    lines.append('')

    lines.append('Sugerencia')
    lines.append('-' * 70)
    if data.get('ok'):
        lines.append('Versión técnicamente madura: OK para distribución interna.')
    else:
        lines.append('Antes de distribuir: resolver observaciones (backend/regresión/endurecimiento).')

    return '\n'.join(lines).strip() + '\n'


def export_technical_closure_bundle(app=None, output_dir: str | None = None, *, include_live: bool = True) -> dict[str, Any]:
    output_dir = output_dir or REPORTES_CIERRE_DIR
    os.makedirs(output_dir, exist_ok=True)
    data = run_technical_closure(app=app, include_live=include_live)
    stamp = _stamp()
    txt_path = os.path.join(output_dir, f'CIERRE_TECNICO_{stamp}.txt')
    json_path = os.path.join(output_dir, f'CIERRE_TECNICO_{stamp}.json')
    zip_path = os.path.join(output_dir, f'CIERRE_TECNICO_{stamp}.zip')

    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write(format_technical_closure_report(data))
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)

    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(txt_path, os.path.basename(txt_path))
        zf.write(json_path, os.path.basename(json_path))

    return {
        'ok': True,
        'data': data,
        'txt_path': os.path.abspath(txt_path),
        'json_path': os.path.abspath(json_path),
        'zip_path': os.path.abspath(zip_path),
        'output_dir': os.path.abspath(output_dir),
    }
