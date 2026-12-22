# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import time
from typing import Any, Callable

from gv_core_config import APP_DIR, BASE_DIR

CARPETA_DIAGNOSTICO_TECNICO = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
CARPETA_DIAGNOSTICO_PROYECTO = os.path.join(APP_DIR, 'DIAGNOSTICO_TECNICO')
ARCHIVO_PLAN_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16C_PLAN_ALIVIO_ARRANQUE.txt')
ARCHIVO_PLAN_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16C_PLAN_ALIVIO_ARRANQUE.json')
ARCHIVO_LEEME_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'LEEME_PRO16_PASO16C.txt')

WARMUP_SPECS = {
    'proveedores_refresco_inicial': {
        'method_name': '_prov_refrescar_lista',
        'delay_ms': 25,
        'label': 'Proveedores: render inicial de lista',
        'tabs': ['Proveedores'],
    },
    'compras_refresco_inicial': {
        'method_name': '_compras_refrescar',
        'delay_ms': 45,
        'label': 'Compras: carga inicial de grilla',
        'tabs': ['Compras'],
    },
    'resumenes_clientes_inicial': {
        'method_name': '_res_refrescar_combo_clientes',
        'delay_ms': 65,
        'label': 'Resúmenes: carga inicial de combo de clientes',
        'tabs': ['Resúmenes de cuenta'],
    },
    'recibos_clientes_inicial': {
        'method_name': '_rec_refrescar_combo_clientes',
        'delay_ms': 85,
        'label': 'Recibos: carga inicial de combo de clientes',
        'tabs': ['Recibos'],
    },
    'cheques_refresco_inicial': {
        'method_name': '_cheques_refrescar',
        'delay_ms': 105,
        'label': 'Cheques: render inicial de planillas',
        'tabs': ['Cheques'],
    },
    'caja_refresco_inicial': {
        'method_name': '_caja_refrescar',
        'delay_ms': 125,
        'label': 'Caja: render inicial de movimientos',
        'tabs': ['Caja'],
    },
}

PRO16D_WARMUP_BASE_DELAY_MS = 220
PRO16D_WARMUP_GAP_MS = 180
PRO16D_WARMUP_STARTUP_WINDOW_MS = 1800


def _ensure_dirs() -> None:
    for folder in (CARPETA_DIAGNOSTICO_TECNICO, CARPETA_DIAGNOSTICO_PROYECTO):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception:
            pass


def _write_text(path: str, text: str) -> None:
    try:
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write(text)
    except Exception:
        pass


def _write_json(path: str, payload: dict[str, Any]) -> None:
    import json

    try:
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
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
            out.append(item)
            seen.add(item)
    return out


def _emit_plan_files() -> None:
    _ensure_dirs()
    lines = [
        'PRO_16 PASO 16C — Alivio de arranque y cargas tempranas',
        '',
        'Objetivo:',
        'Separar la construcción visual mínima de los refrescos y poblaciones pesadas que no son obligatorias para el primer render.',
        '',
        'Estrategia aplicada en esta base:',
        '- mantener las tabs visibles desde el inicio',
        '- diferir solo refrescos/cargas iniciales pesadas',
        '- ejecutar esas cargas apenas el loop de UI queda libre',
        '- si el usuario entra a una tab antes de que corra el warmup, forzar esa carga en ese momento',
        '',
        'Warmups diferidos en arranque:',
        '',
        'Extensión PRO_16 PASO 16D:',
        f'- cola escalonada base={PRO16D_WARMUP_BASE_DELAY_MS} ms',
        f'- separación entre warmups={PRO16D_WARMUP_GAP_MS} ms',
        f'- ventana de warmup guiada={PRO16D_WARMUP_STARTUP_WINDOW_MS} ms',
    ]
    payload: dict[str, Any] = {
        'paso': 'PRO_16 PASO 16C / 16D',
        'objetivo': 'Aliviar arranque y escalonar cargas diferidas sin cambiar la funcionalidad visible',
        'warmups_diferidos': [],
        'warmup_queue': {
            'base_delay_ms': PRO16D_WARMUP_BASE_DELAY_MS,
            'gap_ms': PRO16D_WARMUP_GAP_MS,
            'startup_window_ms': PRO16D_WARMUP_STARTUP_WINDOW_MS,
        },
    }
    for key, spec in WARMUP_SPECS.items():
        lines.append(
            f"- {key}: {spec['label']} | método={spec['method_name']} | delay_ms={spec['delay_ms']} | tabs={', '.join(spec.get('tabs') or [])}"
        )
        payload['warmups_diferidos'].append({
            'key': key,
            'method_name': spec['method_name'],
            'delay_ms': spec['delay_ms'],
            'label': spec['label'],
            'tabs': list(spec.get('tabs') or []),
        })
    lines.extend([
        '',
        'Reglas de seguridad:',
        '- no cambia cálculos ni guardados',
        '- no se alteran validaciones de negocio',
        '- no se eliminan tabs ni controles',
        '- solo se corre en diferido la carga inicial de datos visuales',
        '',
        'Resultado esperado:',
        'mejor primer render, menos bloqueo inicial y misma operatoria funcional.',
        '',
    ])
    text = '\n'.join(lines)
    for path in _mirror_targets(ARCHIVO_PLAN_TXT):
        _write_text(path, text + '\n')
    for path in _mirror_targets(ARCHIVO_PLAN_JSON):
        _write_json(path, payload)
    leeme = '\n'.join([
        'PRO_16 PASO 16C',
        '',
        'Esta base agrega alivio de arranque sin tocar la lógica visible del negocio.',
        'Se difieren solo refrescos y poblaciones iniciales pesadas de tabs principales.',
        'Desde 16D esos warmups se ejecutan en cola escalonada para evitar ráfagas de trabajo apenas abre la app.',
        'Si el usuario entra a una tab antes del warmup programado, la carga se fuerza en ese instante.',
        '',
    ])
    for path in _mirror_targets(ARCHIVO_LEEME_TXT):
        _write_text(path, leeme)


def _diag_record(
    diagnostico: Any,
    name: str,
    elapsed_ms: float,
    *,
    status: str = 'ok',
    detail: str = '',
    force: bool = False,
) -> None:
    try:
        if diagnostico is not None:
            diagnostico.record_event(
                name,
                elapsed_ms,
                category='arranque_liviano',
                status=status,
                detail=detail,
                force=force,
                source='pro16c',
            )
    except Exception:
        pass


def _wrap_once(func: Callable[..., Any], attr_name: str) -> bool:
    return not bool(getattr(func, attr_name, False))


def instalar_optimizacion_arranque_pro16c(cls: Any, *, diagnostico: Any | None = None) -> bool:
    if cls is None:
        return False
    if bool(getattr(cls, '_pro16c_arranque_liviano_instalado', False)):
        return False
    setattr(cls, '_pro16c_arranque_liviano_instalado', True)
    _emit_plan_files()

    def _init_warmup_state(self: Any) -> None:
        # Importante: durante __init__ de Tk todavía no existe self.tk.
        # Usar hasattr/getattr sobre la instancia puede disparar tkinter.__getattr__
        # y entrar en recursión infinita. Acá se trabaja directo contra __dict__.
        state = object.__getattribute__(self, '__dict__')
        if not isinstance(state.get('_pro16c_warmup_jobs'), dict):
            state['_pro16c_warmup_jobs'] = {}
        if not isinstance(state.get('_pro16c_warmup_callbacks'), dict):
            state['_pro16c_warmup_callbacks'] = {}
        if not isinstance(state.get('_pro16c_warmup_done'), set):
            state['_pro16c_warmup_done'] = set()
        if not isinstance(state.get('_pro16c_warmup_labels'), dict):
            state['_pro16c_warmup_labels'] = {}
        if not isinstance(state.get('_pro16d_warmup_meta'), dict):
            state['_pro16d_warmup_meta'] = {}
        if not isinstance(state.get('_pro16d_warmup_order'), list):
            state['_pro16d_warmup_order'] = []
        if ' _pro16d_boot_started_at'.strip() not in state:
            state['_pro16d_boot_started_at'] = time.perf_counter()

    def _execute_warmup(self: Any, key: str, *, source: str = 'scheduled') -> bool:
        _init_warmup_state(self)
        if key in self._pro16c_warmup_done:
            return False
        callback = self._pro16c_warmup_callbacks.pop(key, None)
        self._pro16c_warmup_jobs.pop(key, None)
        label = str(self._pro16c_warmup_labels.get(key, '') or key)
        meta = dict(object.__getattribute__(self, '__dict__').get('_pro16d_warmup_meta', {}).get(key, {}) or {})
        if not callable(callback):
            return False
        started = time.perf_counter()
        status = 'ok'
        order_index = meta.get('order_index')
        scheduled_delay = meta.get('scheduled_delay_ms')
        detail = f'{label} | source={source} | order={order_index} | scheduled_delay_ms={scheduled_delay}'
        try:
            callback()
            self._pro16c_warmup_done.add(key)
            return True
        except Exception as exc:  # noqa: BLE001
            status = f'error:{type(exc).__name__}'
            detail = f'{detail} | {type(exc).__name__}: {exc}'
            raise
        finally:
            elapsed_ms = (time.perf_counter() - started) * 1000.0
            _diag_record(diagnostico, f'pro16c_warmup_{key}', elapsed_ms, status=status, detail=detail, force=False)

    def _schedule_warmup(self: Any, key: str, callback: Callable[[], Any], *, delay_ms: int = 1, label: str = '') -> bool:
        _init_warmup_state(self)
        if key in self._pro16c_warmup_done:
            return False
        if key in self._pro16c_warmup_jobs:
            return False
        state = object.__getattribute__(self, '__dict__')
        self._pro16c_warmup_callbacks[key] = callback
        self._pro16c_warmup_labels[key] = str(label or key)
        requested_delay = max(1, int(delay_ms or 1))
        order = state.get('_pro16d_warmup_order') or []
        if key not in order:
            order.append(key)
            state['_pro16d_warmup_order'] = order
        order_index = order.index(key)
        paced_delay = requested_delay
        if bool(state.get('_pro16c_arranque_en_construccion', False)) or not bool(state.get('_pro16c_arranque_warmup_expirado', False)):
            paced_delay = max(requested_delay, PRO16D_WARMUP_BASE_DELAY_MS + (order_index * PRO16D_WARMUP_GAP_MS))
        state.setdefault('_pro16d_warmup_meta', {})[key] = {
            'label': str(label or key),
            'requested_delay_ms': requested_delay,
            'scheduled_delay_ms': paced_delay,
            'order_index': order_index,
            'scheduled_at': time.time(),
        }
        try:
            self._pro16c_warmup_jobs[key] = self.after(paced_delay, lambda k=key: _execute_warmup(self, k, source='scheduled'))
        except Exception:
            self._pro16c_warmup_jobs[key] = None
            return _execute_warmup(self, key, source='fallback_direct')
        _diag_record(diagnostico, f'pro16d_warmup_programado_{key}', 0.0, detail=f'label={label or key} | requested_delay_ms={requested_delay} | scheduled_delay_ms={paced_delay} | order={order_index}', force=False)
        return True

    def _run_warmup_now(self: Any, key: str, *, source: str = 'forced') -> bool:
        _init_warmup_state(self)
        job = self._pro16c_warmup_jobs.pop(key, None)
        if job is not None:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        return _execute_warmup(self, key, source=source)

    def _maybe_defer_startup_call(
        self: Any,
        key: str,
        callback: Callable[[], Any],
        *,
        delay_ms: int = 1,
        label: str = '',
    ) -> bool:
        if not bool(object.__getattribute__(self, '__dict__').get('_pro16c_arranque_en_construccion', False)):
            return False
        return _schedule_warmup(self, key, callback, delay_ms=delay_ms, label=label)

    cls._pro16c_init_warmup_state = _init_warmup_state
    cls._pro16c_execute_warmup = _execute_warmup
    cls._pro16c_schedule_warmup = _schedule_warmup
    cls._pro16c_run_warmup_now = _run_warmup_now
    cls._pro16c_maybe_defer_startup_call = _maybe_defer_startup_call

    original_init = getattr(cls, '__init__', None)
    if callable(original_init) and _wrap_once(original_init, '_pro16c_arranque_wrapped'):

        def _init_pro16c(self: Any, *args: Any, **kwargs: Any):
            self._pro16c_arranque_en_construccion = True
            self._pro16c_init_warmup_state()
            started = time.perf_counter()
            try:
                return original_init(self, *args, **kwargs)
            finally:
                self._pro16c_arranque_en_construccion = False
                elapsed_ms = (time.perf_counter() - started) * 1000.0
                try:
                    self.after(PRO16D_WARMUP_STARTUP_WINDOW_MS, lambda: setattr(self, '_pro16c_arranque_warmup_expirado', True))
                except Exception:
                    self._pro16c_arranque_warmup_expirado = True
                _diag_record(diagnostico, 'pro16c_boot_window_total', elapsed_ms, detail='warmups_diferidos_habilitados', force=True)

        _init_pro16c._pro16c_arranque_wrapped = True  # type: ignore[attr-defined]
        _init_pro16c._pro16c_original = original_init  # type: ignore[attr-defined]
        cls.__init__ = _init_pro16c

    for key, spec in WARMUP_SPECS.items():
        method_name = str(spec.get('method_name') or '').strip()
        original = getattr(cls, method_name, None)
        if not callable(original) or not _wrap_once(original, '_pro16c_warmup_wrapped'):
            continue
        delay_ms = int(spec.get('delay_ms', 1) or 1)
        label = str(spec.get('label') or key)

        def _make_wrapper(_original: Callable[..., Any], _key: str, _delay_ms: int, _label: str):
            def _wrapped(self: Any, *args: Any, **kwargs: Any):
                if self._pro16c_maybe_defer_startup_call(
                    _key,
                    lambda: _original(self, *args, **kwargs),
                    delay_ms=_delay_ms,
                    label=_label,
                ):
                    return None
                return _original(self, *args, **kwargs)

            _wrapped._pro16c_warmup_wrapped = True  # type: ignore[attr-defined]
            _wrapped._pro16c_original = _original  # type: ignore[attr-defined]
            return _wrapped

        setattr(cls, method_name, _make_wrapper(original, key, delay_ms, label))

    tab_to_warmups: dict[str, list[str]] = {}
    for key, spec in WARMUP_SPECS.items():
        for tab_name in list(spec.get('tabs') or []):
            tab_to_warmups.setdefault(str(tab_name), []).append(key)

    original_tab_changed = getattr(cls, '_on_notebook_tab_changed', None)
    if callable(original_tab_changed) and _wrap_once(original_tab_changed, '_pro16c_tab_changed_wrapped'):

        def _on_notebook_tab_changed_pro16c(self: Any, *args: Any, **kwargs: Any):
            result = original_tab_changed(self, *args, **kwargs)
            try:
                notebook = getattr(self, 'notebook', None)
                selected = notebook.select() if notebook is not None else None
                tab_text = str(notebook.tab(selected, 'text') or '').strip() if notebook is not None and selected else ''
                for key in tab_to_warmups.get(tab_text, []):
                    self._pro16c_run_warmup_now(key, source='tab_selected')
            except Exception:
                pass
            return result

        _on_notebook_tab_changed_pro16c._pro16c_tab_changed_wrapped = True  # type: ignore[attr-defined]
        _on_notebook_tab_changed_pro16c._pro16c_original = original_tab_changed  # type: ignore[attr-defined]
        cls._on_notebook_tab_changed = _on_notebook_tab_changed_pro16c

    return True
