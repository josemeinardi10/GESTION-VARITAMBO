# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import time
from datetime import datetime
from typing import Any, Callable

from gv_core_config import APP_DIR, BASE_DIR

CARPETA_DIAGNOSTICO_TECNICO = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
CARPETA_DIAGNOSTICO_PROYECTO = os.path.join(APP_DIR, 'DIAGNOSTICO_TECNICO')
ARCHIVO_BLOQUEOS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16E_REDUCCION_BLOQUEOS_REFRESH.txt')
ARCHIVO_BLOQUEOS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16E_REDUCCION_BLOQUEOS_REFRESH.json')
ARCHIVO_COALESCENCIA_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16E_COALESCENCIA_REFRESH.txt')
ARCHIVO_COALESCENCIA_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16E_COALESCENCIA_REFRESH.json')
ARCHIVO_LEEME = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'LEEME_PRO16_PASO16E.txt')

REFRESH_TARGETS: dict[str, dict[str, Any]] = {
    '_refresh_client_combos': {
        'label': 'Clientes: combos compartidos',
        'grupo': 'combos',
        'ui_yield_threshold_ms': 80,
    },
    '_res_refrescar_combo_clientes': {
        'label': 'Resúmenes: combo de clientes',
        'grupo': 'combos',
        'ui_yield_threshold_ms': 80,
    },
    '_rec_refrescar_combo_clientes': {
        'label': 'Recibos: combo de clientes',
        'grupo': 'combos',
        'ui_yield_threshold_ms': 80,
    },
    '_prov_refrescar_lista': {
        'label': 'Proveedores: lista principal',
        'grupo': 'grillas',
        'ui_yield_threshold_ms': 120,
    },
    '_compras_refrescar': {
        'label': 'Compras: grilla principal',
        'grupo': 'grillas',
        'ui_yield_threshold_ms': 120,
    },
    '_cheques_refrescar': {
        'label': 'Cheques: planillas',
        'grupo': 'planillas',
        'ui_yield_threshold_ms': 140,
    },
    '_caja_refrescar': {
        'label': 'Caja: movimientos',
        'grupo': 'planillas',
        'ui_yield_threshold_ms': 140,
    },
    '_cli_refrescar_tabla': {
        'label': 'Clientes: grilla principal',
        'grupo': 'grillas',
        'ui_yield_threshold_ms': 120,
    },
    '_productos_refrescar': {
        'label': 'Productos: grilla principal',
        'grupo': 'grillas',
        'ui_yield_threshold_ms': 140,
    },
}

MAX_INLINE_REPLAY = 2
SNAPSHOT_DEBOUNCE_MS = 1200


def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _ensure_dirs() -> None:
    for folder in (CARPETA_DIAGNOSTICO_TECNICO, CARPETA_DIAGNOSTICO_PROYECTO):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception:
            pass


def _mirror_targets(path: str) -> list[str]:
    targets = [path]
    try:
        rel = os.path.relpath(path, CARPETA_DIAGNOSTICO_TECNICO)
        targets.append(os.path.join(CARPETA_DIAGNOSTICO_PROYECTO, rel))
    except Exception:
        pass
    out: list[str] = []
    seen: set[str] = set()
    for item in targets:
        if item not in seen:
            seen.add(item)
            out.append(item)
    return out


def _write_text(path: str, text: str) -> None:
    try:
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write(text)
    except Exception:
        pass


def _write_json(path: str, payload: dict[str, Any]) -> None:
    try:
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _emit_static_files() -> None:
    _ensure_dirs()
    payload = {
        'paso': 'PRO_16 PASO 16E',
        'objetivo': 'Reducir bloqueos por refrescos críticos repetidos sin cambiar la lógica visible.',
        'estrategia': [
            'detectar reentradas sobre refrescos pesados',
            'evitar refrescos anidados duplicados',
            'repetir solo la última solicitud pendiente',
            'ceder update_idletasks al final de refrescos largos',
        ],
        'targets': [],
        'max_inline_replay': MAX_INLINE_REPLAY,
        'snapshot_debounce_ms': SNAPSHOT_DEBOUNCE_MS,
    }
    lines = [
        'PRO_16 PASO 16E — REDUCCIÓN DE BLOQUEOS EN REFRESCOS CRÍTICOS',
        '',
        'Objetivo:',
        'Bajar el costo de ráfagas de refresco en grillas, combos y planillas sin cambiar el comportamiento visible.',
        '',
        'Estrategia aplicada:',
        '- detección de refrescos reentrantes',
        '- supresión de duplicados mientras el refresco base sigue corriendo',
        '- replay solo de la última solicitud pendiente',
        '- update_idletasks al final de refrescos que tardan por encima del umbral',
        '',
        f'MAX_INLINE_REPLAY={MAX_INLINE_REPLAY}',
        f'SNAPSHOT_DEBOUNCE_MS={SNAPSHOT_DEBOUNCE_MS}',
        '',
        'Targets instrumentados:',
    ]
    for method_name, spec in REFRESH_TARGETS.items():
        row = {
            'method_name': method_name,
            'label': spec['label'],
            'grupo': spec['grupo'],
            'ui_yield_threshold_ms': spec['ui_yield_threshold_ms'],
        }
        payload['targets'].append(row)
        lines.append(
            f"- {method_name}: {spec['label']} | grupo={spec['grupo']} | yield_umbral_ms={spec['ui_yield_threshold_ms']}"
        )
    lines.extend([
        '',
        'Reglas de seguridad:',
        '- no se cambian cálculos',
        '- no se alteran validaciones ni guardados',
        '- no se reemplaza la fuente de datos',
        '- solo se evita trabajo duplicado cuando el mismo refresco entra reentrante',
        '',
    ])
    for path in _mirror_targets(ARCHIVO_BLOQUEOS_TXT):
        _write_text(path, '\n'.join(lines) + '\n')
    for path in _mirror_targets(ARCHIVO_BLOQUEOS_JSON):
        _write_json(path, payload)
    for path in _mirror_targets(ARCHIVO_COALESCENCIA_TXT):
        _write_text(path, '\n'.join([
            'PRO_16 PASO 16E — COALESCENCIA DE REFRESCOS',
            '',
            'Mientras un refresco crítico está corriendo, nuevas llamadas al mismo método no disparan otra pasada inmediata.',
            'Se guarda solo la última solicitud pendiente y se reejecuta una sola vez al terminar.',
            '',
        ]))
    for path in _mirror_targets(ARCHIVO_COALESCENCIA_JSON):
        _write_json(path, {
            'paso': 'PRO_16 PASO 16E',
            'modo': 'coalescencia reentrante',
            'descripcion': 'Se conserva solo la última solicitud pendiente durante refrescos anidados.',
        })
    leeme = '\n'.join([
        'PRO_16 PASO 16E',
        '',
        'Esta base baja bloqueos en refrescos críticos sin tocar reglas visibles de negocio.',
        'Se evita repetir refrescos anidados sobre combos, grillas y planillas.',
        'Cuando un refresco ya está corriendo, la última solicitud se rejuega una sola vez al final.',
        '',
    ])
    for path in _mirror_targets(ARCHIVO_LEEME):
        _write_text(path, leeme)


def _diag_record(diagnostico: Any, name: str, elapsed_ms: float, *, status: str = 'ok', detail: str = '', force: bool = False) -> None:
    try:
        if diagnostico is not None:
            diagnostico.record_event(
                name,
                elapsed_ms,
                category='pro16e_refresh',
                status=status,
                detail=detail,
                force=force,
                source='pro16e',
            )
    except Exception:
        pass


def _state_for_instance(obj: Any) -> dict[str, Any]:
    state = object.__getattribute__(obj, '__dict__')
    refresh_state = state.get('_pro16e_refresh_state')
    if not isinstance(refresh_state, dict):
        refresh_state = {}
        state['_pro16e_refresh_state'] = refresh_state
    return refresh_state


def _method_state(obj: Any, method_name: str) -> dict[str, Any]:
    refresh_state = _state_for_instance(obj)
    entry = refresh_state.get(method_name)
    if not isinstance(entry, dict):
        entry = {
            'name': method_name,
            'count': 0,
            'total_ms': 0.0,
            'max_ms': 0.0,
            'last_ms': 0.0,
            'last_at': '',
            'running': False,
            'pending': False,
            'pending_args': (),
            'pending_kwargs': {},
            'reentrant_suppressed': 0,
            'replayed': 0,
            'errors': 0,
            'yield_count': 0,
            'scheduled_job': None,
        }
        refresh_state[method_name] = entry
    return entry


def _safe_after(obj: Any, delay_ms: int, callback: Callable[[], Any]) -> Any:
    try:
        return obj.after(int(delay_ms), callback)
    except Exception:
        return None


def _safe_after_idle(obj: Any, callback: Callable[[], Any]) -> Any:
    try:
        return obj.after_idle(callback)
    except Exception:
        return None


def _safe_after_cancel(obj: Any, job: Any) -> None:
    if not job:
        return
    try:
        obj.after_cancel(job)
    except Exception:
        pass


def _safe_update_idletasks(obj: Any) -> bool:
    try:
        obj.update_idletasks()
        return True
    except Exception:
        return False


def _schedule_snapshot(obj: Any) -> None:
    state = object.__getattribute__(obj, '__dict__')
    old_job = state.get('_pro16e_snapshot_job')
    _safe_after_cancel(obj, old_job)

    def _run() -> None:
        state2 = object.__getattribute__(obj, '__dict__')
        state2['_pro16e_snapshot_job'] = None
        _emit_runtime_snapshot(obj)

    job = _safe_after(obj, SNAPSHOT_DEBOUNCE_MS, _run)
    if job is None:
        _emit_runtime_snapshot(obj)
        state['_pro16e_snapshot_job'] = None
    else:
        state['_pro16e_snapshot_job'] = job


def _emit_runtime_snapshot(obj: Any) -> None:
    _ensure_dirs()
    refresh_state = _state_for_instance(obj)
    rows: list[dict[str, Any]] = []
    total_suppressed = 0
    total_replayed = 0
    total_count = 0
    for method_name, spec in REFRESH_TARGETS.items():
        entry = refresh_state.get(method_name)
        if not isinstance(entry, dict):
            continue
        count = int(entry.get('count') or 0)
        total_ms = float(entry.get('total_ms') or 0.0)
        avg_ms = total_ms / count if count else 0.0
        row = {
            'method_name': method_name,
            'label': spec['label'],
            'grupo': spec['grupo'],
            'count': count,
            'total_ms': round(total_ms, 3),
            'avg_ms': round(avg_ms, 3),
            'max_ms': round(float(entry.get('max_ms') or 0.0), 3),
            'last_ms': round(float(entry.get('last_ms') or 0.0), 3),
            'last_at': str(entry.get('last_at') or ''),
            'reentrant_suppressed': int(entry.get('reentrant_suppressed') or 0),
            'replayed': int(entry.get('replayed') or 0),
            'errors': int(entry.get('errors') or 0),
            'yield_count': int(entry.get('yield_count') or 0),
        }
        rows.append(row)
        total_count += row['count']
        total_suppressed += row['reentrant_suppressed']
        total_replayed += row['replayed']
    rows.sort(key=lambda x: (x['reentrant_suppressed'], x['total_ms'], x['max_ms']), reverse=True)
    payload = {
        'generated_at': _now_iso(),
        'totales': {
            'refresh_calls': total_count,
            'reentrant_suppressed': total_suppressed,
            'replayed': total_replayed,
        },
        'rows': rows,
    }
    lines = [
        'PRO_16 PASO 16E — REDUCCIÓN DE BLOQUEOS EN REFRESCOS CRÍTICOS',
        '',
        f"Generado: {payload['generated_at']}",
        f"Refresh ejecutados: {total_count}",
        f"Reentradas suprimidas: {total_suppressed}",
        f"Replays finales ejecutados: {total_replayed}",
        '',
        'RANKING',
        '',
    ]
    if not rows:
        lines.append('- Sin datos runtime todavía.')
    for idx, row in enumerate(rows, start=1):
        lines.append(
            f"{idx:02d}. {row['method_name']} | {row['label']} | count={row['count']} | total_ms={row['total_ms']} | max_ms={row['max_ms']} | reentradas_suprimidas={row['reentrant_suppressed']} | replays={row['replayed']} | yields={row['yield_count']}"
        )
    for path in _mirror_targets(ARCHIVO_COALESCENCIA_JSON):
        _write_json(path, payload)
    for path in _mirror_targets(ARCHIVO_COALESCENCIA_TXT):
        _write_text(path, '\n'.join(lines) + '\n')


def instalar_optimizacion_refrescos_pro16e(cls: Any, *, diagnostico: Any | None = None) -> bool:
    if cls is None:
        return False
    if bool(getattr(cls, '_pro16e_refrescos_instalados', False)):
        return False
    setattr(cls, '_pro16e_refrescos_instalados', True)
    _emit_static_files()

    def _make_wrapper(method_name: str, old: Callable[..., Any], spec: dict[str, Any]):
        if bool(getattr(old, '_pro16e_wrapped', False)):
            return old

        def _schedule_pending_replay(self: Any, entry: dict[str, Any]) -> None:
            _safe_after_cancel(self, entry.get('scheduled_job'))
            args = tuple(entry.get('pending_args') or ())
            kwargs = dict(entry.get('pending_kwargs') or {})
            entry['pending'] = False
            entry['pending_args'] = ()
            entry['pending_kwargs'] = {}

            def _runner() -> None:
                entry['scheduled_job'] = None
                try:
                    getattr(self, method_name)(*args, **kwargs)
                except Exception:
                    raise

            job = _safe_after_idle(self, _runner)
            entry['scheduled_job'] = job

        def _wrapped(self: Any, *args: Any, **kwargs: Any):
            entry = _method_state(self, method_name)
            if bool(entry.get('running')):
                entry['pending'] = True
                entry['pending_args'] = tuple(args)
                entry['pending_kwargs'] = dict(kwargs)
                entry['reentrant_suppressed'] = int(entry.get('reentrant_suppressed') or 0) + 1
                _diag_record(
                    diagnostico,
                    f'pro16e.{method_name}.reentrada',
                    0.01,
                    detail=f"{spec['label']} | reentrada suprimida",
                    force=False,
                )
                _schedule_snapshot(self)
                return None

            result = None
            replay_index = 0
            current_args = tuple(args)
            current_kwargs = dict(kwargs)
            while True:
                entry['running'] = True
                entry['pending'] = False
                entry['pending_args'] = ()
                entry['pending_kwargs'] = {}
                t0 = time.perf_counter()
                status = 'ok'
                detail = spec['label']
                try:
                    result = old(self, *current_args, **current_kwargs)
                except Exception as exc:
                    status = 'error'
                    entry['errors'] = int(entry.get('errors') or 0) + 1
                    detail = f"{spec['label']} | {type(exc).__name__}: {exc}"
                    raise
                finally:
                    elapsed_ms = (time.perf_counter() - t0) * 1000.0
                    entry['running'] = False
                    entry['count'] = int(entry.get('count') or 0) + 1
                    entry['total_ms'] = float(entry.get('total_ms') or 0.0) + elapsed_ms
                    entry['max_ms'] = max(float(entry.get('max_ms') or 0.0), elapsed_ms)
                    entry['last_ms'] = elapsed_ms
                    entry['last_at'] = _now_iso()
                    if elapsed_ms >= float(spec.get('ui_yield_threshold_ms') or 999999):
                        if _safe_update_idletasks(self):
                            entry['yield_count'] = int(entry.get('yield_count') or 0) + 1
                    _diag_record(
                        diagnostico,
                        f'pro16e.{method_name}',
                        elapsed_ms,
                        status=status,
                        detail=detail + (f' | replay={replay_index}' if replay_index else ''),
                        force=elapsed_ms >= float(spec.get('ui_yield_threshold_ms') or 999999),
                    )
                    _schedule_snapshot(self)
                if bool(entry.get('pending')) and replay_index < MAX_INLINE_REPLAY:
                    replay_index += 1
                    entry['replayed'] = int(entry.get('replayed') or 0) + 1
                    current_args = tuple(entry.get('pending_args') or ())
                    current_kwargs = dict(entry.get('pending_kwargs') or {})
                    continue
                if bool(entry.get('pending')):
                    _schedule_pending_replay(self, entry)
                break
            return result

        try:
            setattr(_wrapped, '__name__', getattr(old, '__name__', method_name))
            setattr(_wrapped, '__doc__', getattr(old, '__doc__', None))
        except Exception:
            pass
        setattr(_wrapped, '_pro16e_wrapped', True)
        setattr(_wrapped, '_pro16e_original', old)
        return _wrapped

    for method_name, spec in REFRESH_TARGETS.items():
        old = getattr(cls, method_name, None)
        if not callable(old):
            continue
        setattr(cls, method_name, _make_wrapper(method_name, old, spec))

    return True
