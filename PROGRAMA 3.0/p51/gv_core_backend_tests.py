# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import tempfile
import zipfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg
from gv_data_backend import (
    DEFAULT_COLLECTIONS,
    DataBackend,
    create_data_backend,
    save_backend_config,
)


REPORTES_TESTS_DIR = os.path.join(cfg.BASE_DIR, 'REPORTES', 'TESTS_BACKEND')


def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _sample_payloads() -> dict[str, Any]:
    return {
        'listas': [
            {
                'nombre': 'Lista prueba',
                'items': [
                    {'codigo': '1', 'descripcion': 'Prod prueba', 'precio': 10.0},
                ],
            }
        ],
        'productos': {
            '_meta': {'next_id': 2, 'next_codigo': 2},
            'items': [
                {
                    'id': 1,
                    'codigo': '1',
                    'descripcion': 'Prod prueba',
                    'rubro': 'General',
                    'unidad': 'UNIDAD',
                    'costo': 5.0,
                    'precio': 10.0,
                    'stock': 3.0,
                    'activo': True,
                }
            ],
            'rubros': ['General'],
            'unidades': ['UNIDAD'],
        },
        'stock_movimientos': {
            '_meta': {'next_id': 2},
            'movs': [
                {
                    'id': 1,
                    'producto_id': 1,
                    'tipo': 'INGRESO',
                    'cantidad': 3.0,
                    'fecha': '2026-03-16',
                    'origen': 'PRUEBA',
                }
            ],
        },
        'clientes': [
            {'id': 1, 'nombre': 'Cliente prueba', 'cuit': '20123456789'},
        ],
        'proveedores': {
            '_meta': {'next_doc': 2, 'next_pago': 2},
            'proveedores': [
                {'id': 1, 'nombre': 'Proveedor prueba', 'cuit': '30712345678'},
            ],
            'data': {
                '1': {'docs': [], 'pagos': []},
            },
        },
        'resumenes': {
            '_meta': {'next_stmt_num': 2, 'next_item_id': 2},
            'clientes': {
                '1': {
                    'items': [
                        {'id': 1, 'detalle': 'Item prueba', 'importe': 100.0, 'pagado': False},
                    ]
                }
            },
        },
        'recibos': {
            '_meta': {'next_num': 2},
            'clientes': {
                '1': [
                    {'num': 1, 'fecha': '2026-03-16', 'importe': 50.0, 'forma': 'Transferencia'},
                ]
            },
        },
        'facturas': {
            '_meta': {'next_num': 2},
            'clientes': {
                '1': [
                    {
                        'numero': 1,
                        'fecha': '2026-03-16',
                        'tipo': 'Factura C',
                        'subtotal': 10.0,
                        'iva': 2.1,
                        'total': 12.1,
                        'items': [
                            {'producto_id': 1, 'cantidad': 1.0, 'precio': 12.1},
                        ],
                    }
                ]
            },
            'consumidor_final': [],
        },
        'caja': {
            '_meta': {'next_id': 2},
            'movs': [
                {'id': 1, 'fecha': '2026-03-16', 'tipo': 'Ingreso', 'importe': 12.1, 'categoria': 'Ventas'},
            ],
        },
        'compras': {
            '_meta': {'next_id': 2, 'next_pedido': 2},
            'items': [
                {
                    'id': 1,
                    'fecha': '2026-03-16',
                    'producto_id': 1,
                    'cantidad': 2.0,
                    'precio': 5.0,
                    'estado': 'COMPRADO',
                    'proveedor': 'Proveedor prueba',
                }
            ],
        },
        'auditoria_usuarios': {
            '_meta': {'next_id': 2},
            'items': [
                {
                    'id': 1,
                    'fecha': '2026-03-16 10:00:00',
                    'usuario_id': 1,
                    'usuario': 'admin',
                    'nombre': 'Administrador',
                    'rol': 'Administrador',
                    'accion': 'PRUEBA',
                    'modulo': 'TEST',
                    'detalle': 'Evento de auditoría de prueba',
                    'resultado': 'OK',
                    'extra': {},
                }
            ],
        },
        'seguridad_operativa': {
            '_meta': {'version': 1},
            'policy': {'max_intentos_fallidos': 5, 'minutos_bloqueo': 15, 'minutos_inactividad': 0, 'confirmar_operaciones_sensibles': True},
            'users': {},
        },
    }


def _temp_file_map(base_dir: str) -> dict[str, str]:
    names = {
        'listas': 'listas_guardadas.json',
        'productos': 'productos.json',
        'stock_movimientos': 'stock_movimientos.json',
        'clientes': 'clientes.json',
        'proveedores': 'proveedores.json',
        'resumenes': 'resumenes_cuenta.json',
        'recibos': 'recibos.json',
        'facturas': 'facturas.json',
        'caja': 'caja.json',
        'compras': 'compras.json',
        'auditoria_usuarios': 'auditoria_usuarios.json',
        'seguridad_operativa': 'seguridad_operativa.json',
        'archivos_generados': 'archivos_generados.json',
    }
    return {key: os.path.join(base_dir, filename) for key, filename in names.items()}


def _build_temp_backend() -> tuple[DataBackend, str, str]:
    tmpdir = tempfile.mkdtemp(prefix='gv_backend_tests_')
    config_path = os.path.join(tmpdir, 'data_backend_config.json')
    save_backend_config({'mode': 'local_json'}, path=config_path)
    backend = create_data_backend(config_path=config_path, file_map=_temp_file_map(tmpdir))
    return backend, tmpdir, config_path


def _test_entry(name: str, ok: bool, detail: str = '', *, category: str = 'laboratorio', status: str | None = None, extra: dict[str, Any] | None = None) -> dict[str, Any]:
    if status is None:
        status = 'ok' if ok else 'error'
    return {
        'name': name,
        'category': category,
        'ok': bool(ok),
        'status': status,
        'detail': str(detail or ''),
        'extra': dict(extra or {}),
    }


def _add_case(target: list[dict[str, Any]], name: str, func, *, category: str = 'laboratorio') -> None:
    try:
        res = func()
        if isinstance(res, dict):
            entry = {
                'name': name,
                'category': category,
                'ok': bool(res.get('ok', False)),
                'status': str(res.get('status') or ('ok' if res.get('ok') else 'error')),
                'detail': str(res.get('detail') or ''),
                'extra': dict(res.get('extra') or {}),
            }
        else:
            entry = _test_entry(name, bool(res), '', category=category)
    except Exception as exc:
        entry = _test_entry(name, False, f'{type(exc).__name__}: {exc}', category=category)
    target.append(entry)


def _count_failed_integrity(checks: list[dict[str, Any]]) -> int:
    return len([row for row in (checks or []) if not row.get('ok')])


def run_backend_automatic_tests(app=None, backend: DataBackend | None = None, *, include_live: bool = True) -> dict[str, Any]:
    tests: list[dict[str, Any]] = []
    artifacts: dict[str, Any] = {}
    laboratorio_backend = None
    tmpdir = ''
    try:
        laboratorio_backend, tmpdir, _config_path = _build_temp_backend()
        payloads = _sample_payloads()

        def case_estado_inicial():
            st = laboratorio_backend.status()
            expected = sorted(DEFAULT_COLLECTIONS.keys())
            actual = sorted((st.get('collections') or {}).keys())
            ok = st.get('mode') == 'local_json' and actual == expected and not st.get('runtime_error')
            return _test_entry(
                'Estado inicial del backend temporal',
                ok,
                f"modo={st.get('mode')} | colecciones={len(actual)} | runtime={'sin error' if not st.get('runtime_error') else st.get('runtime_error')}",
                extra={'collections': actual},
            )

        def case_defaults():
            mismatches = []
            for name, default in DEFAULT_COLLECTIONS.items():
                data = laboratorio_backend.load_collection(name, copy.deepcopy(default))
                if isinstance(default, dict) and not isinstance(data, dict):
                    mismatches.append(name)
                elif isinstance(default, list) and not isinstance(data, list):
                    mismatches.append(name)
            ok = not mismatches
            return _test_entry('Carga de estructuras por defecto', ok, 'Tipos correctos en todas las colecciones' if ok else f'Tipos inválidos: {", ".join(mismatches)}', extra={'mismatches': mismatches})

        def case_roundtrip():
            laboratorio_backend.save_collection('productos', copy.deepcopy(payloads['productos']))
            laboratorio_backend.save_collection('clientes', copy.deepcopy(payloads['clientes']))
            prod = laboratorio_backend.load_collection('productos', {})
            cli = laboratorio_backend.load_collection('clientes', [])
            ok = isinstance(prod, dict) and len(prod.get('items', []) or []) == 1 and isinstance(cli, list) and len(cli) == 1
            return _test_entry('Guardado/carga simple', ok, f"productos={len(prod.get('items', []) or [])} | clientes={len(cli)}")

        def case_save_many():
            laboratorio_backend.save_many({
                'caja': copy.deepcopy(payloads['caja']),
                'compras': copy.deepcopy(payloads['compras']),
                'stock_movimientos': copy.deepcopy(payloads['stock_movimientos']),
            })
            caja = laboratorio_backend.load_collection('caja', {})
            compras = laboratorio_backend.load_collection('compras', {})
            movs = laboratorio_backend.load_collection('stock_movimientos', {})
            ok = len(caja.get('movs', []) or []) == 1 and len(compras.get('items', []) or []) == 1 and len(movs.get('movs', []) or []) == 1
            return _test_entry('Guardado agrupado save_many', ok, f"caja={len(caja.get('movs', []) or [])} | compras={len(compras.get('items', []) or [])} | stock={len(movs.get('movs', []) or [])}")

        def case_save_many_rollback():
            antes_clientes = laboratorio_backend.load_collection('clientes', [])
            antes_caja = laboratorio_backend.load_collection('caja', {})
            original = laboratorio_backend.save_collection
            state = {'failed': False}

            def _patched(name, data):
                if name == 'caja' and not state['failed']:
                    state['failed'] = True
                    raise RuntimeError('Falla simulada de rollback')
                return original(name, data)

            laboratorio_backend.save_collection = _patched  # type: ignore[method-assign]
            try:
                try:
                    laboratorio_backend.save_many({
                        'clientes': copy.deepcopy(payloads['clientes']),
                        'caja': {'_meta': {'next_id': 99}, 'movs': [{'id': 88}]},
                    })
                except RuntimeError:
                    pass
            finally:
                laboratorio_backend.save_collection = original  # type: ignore[method-assign]
            despues_clientes = laboratorio_backend.load_collection('clientes', [])
            despues_caja = laboratorio_backend.load_collection('caja', {})
            ok = despues_clientes == antes_clientes and despues_caja == antes_caja
            return _test_entry('Rollback de save_many ante error', ok, 'Restauración correcta de snapshots locales' if ok else 'Los datos no volvieron al estado anterior')

        def case_integridad():
            for name, data in payloads.items():
                laboratorio_backend.save_collection(name, copy.deepcopy(data))
            integ = laboratorio_backend.validate_integrity()
            failed = _count_failed_integrity(integ.get('checks', []))
            ok = bool(integ.get('ok')) and failed == 0
            return _test_entry('Validación de integridad', ok, f'checks={len(integ.get("checks", []) or [])} | fallidos={failed}', extra={'integrity': integ})

        def case_compare_legacy():
            comp = laboratorio_backend.compare_with_legacy_json()
            dif = len([row for row in (comp.get('rows') or []) if not row.get('same_type') or not row.get('same_count')])
            ok = bool(comp.get('ok')) and dif == 0
            return _test_entry('Comparación con JSON legacy', ok, f'filas={len(comp.get("rows", []) or [])} | diferencias={dif}', extra={'compare': comp})

        def case_diagnose():
            diag = laboratorio_backend.diagnose_backend()
            ok = all(key in diag for key in ('status', 'integrity', 'legacy_compare', 'logs', 'logs_summary'))
            return _test_entry('Diagnóstico backend', ok, 'Estructura completa de diagnóstico' if ok else 'Faltan claves esperadas', extra={'keys': sorted(diag.keys())})

        def case_export_health():
            path = laboratorio_backend.export_health_report(os.path.join(tmpdir, 'chequeo_backend.txt'))
            ok = os.path.exists(path)
            if ok:
                with open(path, 'r', encoding='utf-8') as fh:
                    txt = fh.read()
                ok = 'CHEQUEO COMPLETO DEL BACKEND' in txt
            artifacts['health_report'] = path
            return _test_entry('Exportación de chequeo backend', ok, os.path.basename(path))

        def case_export_diag():
            path = laboratorio_backend.export_diagnostic_json(os.path.join(tmpdir, 'diagnostico_backend.json'))
            ok = os.path.exists(path)
            if ok:
                with open(path, 'r', encoding='utf-8') as fh:
                    data = json.load(fh)
                ok = 'status' in data and 'integrity' in data
            artifacts['diagnostic_json'] = path
            return _test_entry('Exportación de diagnóstico JSON', ok, os.path.basename(path))

        def case_export_tech():
            path = laboratorio_backend.export_technical_report(os.path.join(tmpdir, 'reporte_tecnico_backend.txt'))
            ok = os.path.exists(path)
            if ok:
                with open(path, 'r', encoding='utf-8') as fh:
                    txt = fh.read()
                ok = 'REPORTE TÉCNICO BACKEND' in txt
            artifacts['technical_report'] = path
            return _test_entry('Exportación de reporte técnico', ok, os.path.basename(path))

        def case_backup():
            path = laboratorio_backend.create_backup_zip(os.path.join(tmpdir, 'backup_backend.zip'))
            ok = os.path.exists(path)
            names: list[str] = []
            if ok:
                with zipfile.ZipFile(path, 'r') as zf:
                    names = sorted(zf.namelist())
                ok = 'backend_snapshot.json' in names and 'backend_report.txt' in names
            artifacts['backup_zip'] = path
            return _test_entry('Creación de backup ZIP', ok, ', '.join(names) if names else os.path.basename(path), extra={'zip_entries': names})

        _add_case(tests, 'Estado inicial del backend temporal', case_estado_inicial)
        _add_case(tests, 'Carga de estructuras por defecto', case_defaults)
        _add_case(tests, 'Guardado/carga simple', case_roundtrip)
        _add_case(tests, 'Guardado agrupado save_many', case_save_many)
        _add_case(tests, 'Rollback de save_many ante error', case_save_many_rollback)
        _add_case(tests, 'Validación de integridad', case_integridad)
        _add_case(tests, 'Comparación con JSON legacy', case_compare_legacy)
        _add_case(tests, 'Diagnóstico backend', case_diagnose)
        _add_case(tests, 'Exportación de chequeo backend', case_export_health)
        _add_case(tests, 'Exportación de diagnóstico JSON', case_export_diag)
        _add_case(tests, 'Exportación de reporte técnico', case_export_tech)
        _add_case(tests, 'Creación de backup ZIP', case_backup)
    finally:
        if laboratorio_backend is not None:
            artifacts['temp_dir'] = tmpdir

    if include_live:
        backend_real = backend
        if backend_real is None and app is not None:
            backend_real = getattr(app, 'data_backend', None)
        if backend_real is None:
            try:
                backend_real = create_data_backend()
            except Exception as exc:
                tests.append(_test_entry('Entorno real: inicialización backend', False, f'{type(exc).__name__}: {exc}', category='entorno_real'))
                backend_real = None
        if backend_real is not None:
            def live_status():
                st = backend_real.status()
                ok = bool(st.get('mode'))
                detail = f"modo={st.get('mode')} | configurado={st.get('configured_mode')} | runtime={st.get('runtime_error') or 'sin error'}"
                return _test_entry('Entorno real: estado backend', ok, detail, category='entorno_real', extra={'status': st})

            def live_integrity():
                integ = backend_real.validate_integrity()
                failed = _count_failed_integrity(integ.get('checks', []))
                if integ.get('ok'):
                    return _test_entry('Entorno real: integridad', True, f'checks={len(integ.get("checks", []) or [])} | fallidos=0', category='entorno_real', extra={'integrity': integ})
                return _test_entry('Entorno real: integridad', True, f'Con observaciones: fallidos={failed}', category='entorno_real', status='warning', extra={'integrity': integ})

            def live_compare():
                comp = backend_real.compare_with_legacy_json()
                dif = len([row for row in (comp.get('rows') or []) if not row.get('same_type') or not row.get('same_count')])
                if comp.get('ok'):
                    return _test_entry('Entorno real: comparación legacy', True, f'diferencias=0 | filas={len(comp.get("rows", []) or [])}', category='entorno_real', extra={'compare': comp})
                return _test_entry('Entorno real: comparación legacy', True, f'Con diferencias detectadas={dif}', category='entorno_real', status='warning', extra={'compare': comp})

            def live_health():
                data = backend_real.run_health_check()
                if data.get('ok'):
                    return _test_entry('Entorno real: chequeo completo', True, f"warnings={len(data.get('warnings', []) or [])} | recomendaciones={len(data.get('recommendations', []) or [])}", category='entorno_real', extra={'health': data})
                return _test_entry('Entorno real: chequeo completo', True, f"Con observaciones: warnings={len(data.get('warnings', []) or [])} | recomendaciones={len(data.get('recommendations', []) or [])}", category='entorno_real', status='warning', extra={'health': data})

            _add_case(tests, 'Entorno real: estado backend', live_status, category='entorno_real')
            _add_case(tests, 'Entorno real: integridad', live_integrity, category='entorno_real')
            _add_case(tests, 'Entorno real: comparación legacy', live_compare, category='entorno_real')
            _add_case(tests, 'Entorno real: chequeo completo', live_health, category='entorno_real')

            if str(getattr(getattr(backend_real, 'config', None), 'mode', '') or '').strip().lower() == 'postgres':
                def live_pg_conn():
                    ok, msg = backend_real.test_connection()
                    if ok:
                        return _test_entry('Entorno real: conexión PostgreSQL', True, msg, category='entorno_real')
                    return _test_entry('Entorno real: conexión PostgreSQL', True, msg, category='entorno_real', status='warning')
                _add_case(tests, 'Entorno real: conexión PostgreSQL', live_pg_conn, category='entorno_real')

    total = len(tests)
    passed = len([t for t in tests if t.get('status') == 'ok'])
    warnings = len([t for t in tests if t.get('status') == 'warning'])
    failed = len([t for t in tests if t.get('status') == 'error'])
    return {
        'generated_at': _now_iso(),
        'ok': failed == 0,
        'summary': {
            'total': total,
            'passed': passed,
            'warnings': warnings,
            'failed': failed,
        },
        'tests': tests,
        'artifacts': artifacts,
    }


def format_backend_automatic_tests_report(data: dict[str, Any]) -> str:
    data = dict(data or {})
    summary = data.get('summary') or {}
    lines = [
        'PRUEBAS AUTOMÁTICAS DE BACKEND',
        '=' * 40,
        f"Generado: {data.get('generated_at', '')}",
        f"Resultado general: {'OK' if data.get('ok') else 'CON ERRORES'}",
        f"Total: {summary.get('total', 0)} | OK: {summary.get('passed', 0)} | Advertencias: {summary.get('warnings', 0)} | Errores: {summary.get('failed', 0)}",
        '',
    ]
    actual_category = None
    labels = {
        'laboratorio': 'LABORATORIO TEMPORAL',
        'entorno_real': 'ENTORNO REAL',
    }
    for row in data.get('tests', []) or []:
        category = row.get('category') or 'otros'
        if category != actual_category:
            if actual_category is not None:
                lines.append('')
            lines.extend([labels.get(category, str(category).upper()), '-' * 40])
            actual_category = category
        status = str(row.get('status') or ('ok' if row.get('ok') else 'error')).lower()
        tag = {'ok': 'OK', 'warning': 'ADVERTENCIA', 'error': 'ERROR'}.get(status, status.upper())
        lines.append(f"[{tag}] {row.get('name', '')}")
        detail = str(row.get('detail') or '').strip()
        if detail:
            lines.append(f"    {detail}")
    artifacts = data.get('artifacts') or {}
    visible_artifacts = {k: v for k, v in artifacts.items() if k != 'temp_dir'}
    if visible_artifacts:
        lines.extend(['', 'ARCHIVOS GENERADOS EN LA PRUEBA', '-' * 40])
        for key, path in visible_artifacts.items():
            lines.append(f"- {key}: {path}")
    return '\n'.join(lines).strip() + '\n'


def export_backend_automatic_tests_bundle(app=None, backend: DataBackend | None = None, output_dir: str | None = None, *, include_live: bool = True) -> dict[str, Any]:
    output_dir = output_dir or REPORTES_TESTS_DIR
    os.makedirs(output_dir, exist_ok=True)
    data = run_backend_automatic_tests(app=app, backend=backend, include_live=include_live)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    txt_path = os.path.join(output_dir, f'pruebas_backend_{stamp}.txt')
    json_path = os.path.join(output_dir, f'pruebas_backend_{stamp}.json')
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write(format_backend_automatic_tests_report(data))
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return {
        'data': data,
        'txt_path': txt_path,
        'json_path': json_path,
        'output_dir': output_dir,
    }
