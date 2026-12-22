from __future__ import annotations

import datetime as _dt
import json
import os
from typing import Any
import tkinter as tk

from gv_core_config import BASE_DIR

RELEVANT_DOMAINS = ('cheques', 'cheques_propios', 'proveedores', 'caja', 'ctacte', 'recibos')
DIAG_DIR = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
DIAG_LOG = os.path.join(DIAG_DIR, 'PRO16_CHEQUES_SYNC.jsonl')


def _now_iso() -> str:
    return _dt.datetime.now().isoformat(timespec='seconds')


def _append_log(event: dict[str, Any]) -> None:
    try:
        os.makedirs(DIAG_DIR, exist_ok=True)
        payload = dict(event or {})
        payload.setdefault('timestamp', _now_iso())
        with open(DIAG_LOG, 'a', encoding='utf-8') as fh:
            fh.write(json.dumps(payload, ensure_ascii=False) + '\n')
    except Exception:
        pass


def _backend_mode(app) -> str:
    try:
        backend = getattr(app, 'data_backend', None)
        mode = str(getattr(backend, 'mode', getattr(getattr(backend, 'config', None), 'mode', '')) or '').strip().lower()
        return mode or 'local_json'
    except Exception:
        return 'local_json'


def _current_user(app) -> str:
    try:
        return str((getattr(app, 'usuario_actual', None) or {}).get('usuario') or '').strip()
    except Exception:
        return ''


def _load_operational_payload(app) -> dict[str, Any]:
    backend = getattr(app, 'data_backend', None)
    default_payload = {'_meta': {'version': 1}, 'dominios': {}}
    if backend is None:
        return default_payload
    loader = getattr(backend, 'load_collection_fresh', None)
    if not callable(loader):
        loader = getattr(backend, 'load_collection', None)
    if not callable(loader):
        return default_payload
    try:
        payload = loader('sincronizacion_operativa', default_payload)
    except Exception:
        payload = default_payload
    return dict(payload or {}) if isinstance(payload, dict) else default_payload


def _normalize_marker(row: dict[str, Any] | None) -> dict[str, str]:
    data = dict(row or {})
    return {
        'updated_at': str(data.get('updated_at') or '').strip(),
        'detail': str(data.get('detail') or '').strip(),
        'user': str(data.get('user') or data.get('usuario') or '').strip(),
        'host': str(data.get('host') or '').strip(),
    }


def _extract_relevant_markers(payload: dict[str, Any] | None) -> dict[str, dict[str, str]]:
    dominios = dict((payload or {}).get('dominios') or {})
    out: dict[str, dict[str, str]] = {}
    for domain in RELEVANT_DOMAINS:
        out[domain] = _normalize_marker(dominios.get(domain) or {})
    return out


def _marker_signature(row: dict[str, str] | None) -> str:
    data = dict(row or {})
    return '|'.join([
        str(data.get('updated_at') or '').strip(),
        str(data.get('detail') or '').strip(),
        str(data.get('user') or '').strip(),
        str(data.get('host') or '').strip(),
    ])


def _set_banner(app, text: str = '', *, level: str = 'info', own: bool = False) -> None:
    targets = []
    if own:
        targets.append((getattr(app, 'cp_sync_var', None), getattr(app, 'cp_sync_label', None)))
    else:
        targets.append((getattr(app, 'chk_sync_var', None), getattr(app, 'chk_sync_label', None)))
    for var, lbl in targets:
        if var is not None:
            try:
                var.set(str(text or '').strip())
            except Exception:
                pass
        if lbl is not None:
            try:
                fg = '#0b5394'
                if level == 'warning':
                    fg = '#8a5a00'
                elif level == 'error':
                    fg = '#990000'
                elif not text:
                    fg = '#666666'
                lbl.configure(fg=fg)
            except Exception:
                pass


def _set_general_banner(app, text: str = '', *, level: str = 'info') -> None:
    _set_banner(app, text, level=level, own=False)
    _set_banner(app, text, level=level, own=True)


def _visible_child_toplevels(app) -> list[Any]:
    out = []
    try:
        children = list(app.winfo_children())
    except Exception:
        children = []
    for child in children:
        try:
            if not isinstance(child, tk.Toplevel):
                continue
            if not child.winfo_exists():
                continue
            state = ''
            try:
                state = str(child.state() or '').strip().lower()
            except Exception:
                state = ''
            if state == 'withdrawn':
                continue
            out.append(child)
        except Exception:
            continue
    return out


def _has_active_form(app) -> tuple[bool, str]:
    try:
        grab_widget = app.grab_current()
    except Exception:
        grab_widget = None
    if grab_widget is not None and grab_widget is not app:
        return True, 'Hay un formulario activo.'
    tops = _visible_child_toplevels(app)
    if tops:
        try:
            title = str(tops[0].title() or '').strip()
        except Exception:
            title = ''
        return True, ('Hay una ventana activa.' if not title else f'Hay una ventana activa: {title}.')
    return False, ''


def _refresh_cheques_views(app, changed_domains: list[str]) -> None:
    changed = {str(d or '').strip().lower() for d in list(changed_domains or []) if str(d or '').strip()}
    refresh_terceros = bool(changed & {'cheques', 'recibos'})
    refresh_propios = bool(changed & {'cheques_propios'})
    refresh_prov = bool(changed & {'proveedores', 'caja', 'ctacte', 'recibos', 'cheques', 'cheques_propios'})
    if refresh_terceros and hasattr(app, '_pro16_chk_cache_terceros'):
        try:
            app._pro16_chk_cache_terceros = []
        except Exception:
            pass
    if refresh_propios and hasattr(app, '_pro16_chk_cache_propios'):
        try:
            app._pro16_chk_cache_propios = []
        except Exception:
            pass
    try:
        if refresh_terceros:
            if hasattr(app, '_cheques_refrescar'):
                app._cheques_refrescar()
            elif hasattr(app, '_cheques_autocarga_visible'):
                app._cheques_autocarga_visible('remote_sync_apply_terceros')
    except Exception:
        pass
    try:
        if refresh_propios and hasattr(app, '_cp_refrescar'):
            app._cp_refrescar()
    except Exception:
        pass
    if refresh_prov:
        try:
            if hasattr(app, '_prov_refrescar_detalle'):
                app._prov_refrescar_detalle()
        except Exception:
            pass
    try:
        if hasattr(app, 'after'):
            if refresh_terceros:
                app.after(800, lambda: getattr(app, '_cheques_refrescar', lambda *_: None)())
            if refresh_propios:
                app.after(950, lambda: getattr(app, '_cp_refrescar', lambda *_: None)())
            if refresh_prov and hasattr(app, '_prov_refrescar_detalle'):
                app.after(1100, lambda: app._prov_refrescar_detalle())
    except Exception:
        pass


def _active_tab_name(app) -> str:
    try:
        return str(app.notebook.tab(app.notebook.select(), 'text') or '').strip()
    except Exception:
        return ''


def _window_is_iconic(app) -> bool:
    try:
        return str(app.state() or '').strip().lower() == 'iconic'
    except Exception:
        return False


def _adaptive_interval_ms(app, *, urgent: bool = False) -> int:
    if urgent:
        return 1600
    try:
        pending = bool(getattr(app, '_pro16_cheques_sync_pending', {}) or {})
    except Exception:
        pending = False
    if pending:
        return 2200
    if _window_is_iconic(app):
        return 15000
    active_tab = _active_tab_name(app).strip().lower()
    if active_tab == 'cheques':
        return 2800
    active_form, _reason = _has_active_form(app)
    if active_form:
        return 5000
    return 9000


def _schedule_next(app, delay_ms: int | None = None) -> None:
    try:
        if getattr(app, '_pro16_cheques_sync_after_id', None):
            app.after_cancel(app._pro16_cheques_sync_after_id)
    except Exception:
        pass
    interval = int(delay_ms or _adaptive_interval_ms(app))
    delay = max(1200, interval)
    try:
        app._pro16_cheques_sync_after_id = app.after(delay, app._pro16_cheques_sync_tick)
    except Exception:
        app._pro16_cheques_sync_after_id = None


def _pro16_cheques_sync_stop(self) -> None:
    try:
        if getattr(self, '_pro16_cheques_sync_after_id', None):
            self.after_cancel(self._pro16_cheques_sync_after_id)
    except Exception:
        pass
    self._pro16_cheques_sync_after_id = None


def _pro16_cheques_sync_mark_local(self, domain: str, marker: dict[str, Any] | None = None) -> None:
    domain_key = str(domain or '').strip().lower()
    if domain_key not in RELEVANT_DOMAINS:
        return
    baseline = dict(getattr(self, '_pro16_cheques_sync_baseline', {}) or {})
    if marker is None:
        payload = _load_operational_payload(self)
        marker = (_extract_relevant_markers(payload) or {}).get(domain_key) or {}
    baseline[domain_key] = _normalize_marker(marker)
    self._pro16_cheques_sync_baseline = baseline
    pending = dict(getattr(self, '_pro16_cheques_sync_pending', {}) or {})
    pending.pop(domain_key, None)
    self._pro16_cheques_sync_pending = pending


def _pro16_cheques_sync_apply_pending(self) -> bool:
    pending = dict(getattr(self, '_pro16_cheques_sync_pending', {}) or {})
    if not pending:
        return False
    active_form, reason = _has_active_form(self)
    changed_names = sorted(pending.keys())
    if active_form:
        msg = f'Se detectaron cambios remotos pendientes en Cheques ({", ".join(changed_names)}). Se aplicarán al cerrar el formulario activo.'
        _set_general_banner(self, msg, level='warning')
        self._pro16_cheques_sync_last_message = msg
        self._pro16_cheques_sync_last_reason = reason or 'formulario_activo'
        return False
    _refresh_cheques_views(self, changed_names)
    msg = f'Se detectó un cambio remoto en Cheques ({", ".join(changed_names)}). La vista fue actualizada.'
    _set_general_banner(self, msg, level='info')
    self._pro16_cheques_sync_last_message = msg
    self._pro16_cheques_sync_last_reason = 'aplicado'
    self._pro16_cheques_sync_last_applied_at = _now_iso()
    self._pro16_cheques_sync_pending = {}
    payload = _load_operational_payload(self)
    self._pro16_cheques_sync_baseline = _extract_relevant_markers(payload)
    _append_log({'event': 'apply_pending', 'domains': changed_names, 'active_tab': _active_tab_name(self)})
    return True


def _pro16_cheques_sync_tick(self) -> None:
    self._pro16_cheques_sync_after_id = None
    if _backend_mode(self) != 'postgres':
        self._pro16_cheques_sync_last_message = 'Sincronización de Cheques en espera: backend no PostgreSQL.'
        _schedule_next(self, 10000)
        return
    payload = _load_operational_payload(self)
    current = _extract_relevant_markers(payload)
    baseline = dict(getattr(self, '_pro16_cheques_sync_baseline', {}) or {})
    if not baseline:
        self._pro16_cheques_sync_baseline = current
        self._pro16_cheques_sync_last_message = 'Línea base de sincronización de Cheques tomada.'
        _schedule_next(self, _adaptive_interval_ms(self))
        return

    changed: dict[str, dict[str, str]] = {}
    for domain in RELEVANT_DOMAINS:
        before = baseline.get(domain) or {}
        after = current.get(domain) or {}
        if _marker_signature(before) != _marker_signature(after):
            changed[domain] = after
    if not changed:
        if getattr(self, '_pro16_cheques_sync_pending', None):
            self._pro16_cheques_sync_apply_pending()
        _schedule_next(self, _adaptive_interval_ms(self))
        return

    pending = dict(getattr(self, '_pro16_cheques_sync_pending', {}) or {})
    pending.update(changed)
    self._pro16_cheques_sync_pending = pending
    names = sorted(pending.keys())
    self._pro16_cheques_sync_last_message = f'Cambios remotos detectados en Cheques: {", ".join(names)}'
    self._pro16_cheques_sync_last_reason = 'detectado'
    self._pro16_cheques_sync_last_detected_at = _now_iso()
    _append_log({'event': 'detect', 'domains': names, 'active_tab': _active_tab_name(self)})
    self._pro16_cheques_sync_apply_pending()
    _schedule_next(self, _adaptive_interval_ms(self, urgent=True))


def _pro16_cheques_sync_start(self) -> None:
    if getattr(self, '_pro16_cheques_sync_started', False):
        return
    self._pro16_cheques_sync_started = True
    self._pro16_cheques_sync_interval_ms = int(getattr(self, '_pro16_cheques_sync_interval_ms', 6500) or 6500)
    self._pro16_cheques_sync_pending = {}
    self._pro16_cheques_sync_baseline = _extract_relevant_markers(_load_operational_payload(self))
    self._pro16_cheques_sync_last_message = 'Monitor de sincronización de Cheques activo.'
    self._pro16_cheques_sync_last_reason = 'inicio'
    _append_log({'event': 'start', 'mode': _backend_mode(self), 'user': _current_user(self)})
    _schedule_next(self, _adaptive_interval_ms(self, urgent=True))


def bind_cheques_sync_methods(cls) -> None:
    cls._pro16_cheques_sync_stop = _pro16_cheques_sync_stop
    cls._pro16_cheques_sync_mark_local = _pro16_cheques_sync_mark_local
    cls._pro16_cheques_sync_apply_pending = _pro16_cheques_sync_apply_pending
    cls._pro16_cheques_sync_tick = _pro16_cheques_sync_tick
    cls._pro16_cheques_sync_start = _pro16_cheques_sync_start

    old_init = getattr(cls, '__init__')
    def _init_wrapped(self, *args, **kwargs):
        old_init(self, *args, **kwargs)
        self._pro16_cheques_sync_started = False
        self._pro16_cheques_sync_after_id = None
        self._pro16_cheques_sync_pending = {}
        self._pro16_cheques_sync_baseline = {}
        self._pro16_cheques_sync_last_message = ''
        self._pro16_cheques_sync_last_reason = ''
        self._pro16_cheques_sync_interval_ms = 6500
        try:
            self.after(4200, self._pro16_cheques_sync_start)
        except Exception:
            pass
    cls.__init__ = _init_wrapped

    old_destroy = getattr(cls, 'destroy', None)
    if callable(old_destroy):
        def _destroy_wrapped(self):
            try:
                self._pro16_cheques_sync_stop()
            except Exception:
                pass
            return old_destroy(self)
        cls.destroy = _destroy_wrapped

    old_visible = getattr(cls, '_cheques_on_tab_visible', None)
    if callable(old_visible):
        def _visible_wrapped(self, *args, **kwargs):
            result = old_visible(self, *args, **kwargs)
            try:
                if getattr(self, '_pro16_cheques_sync_pending', None):
                    self.after(150, self._pro16_cheques_sync_apply_pending)
                self.after(220, lambda: _schedule_next(self, _adaptive_interval_ms(self, urgent=True)))
            except Exception:
                pass
            return result
        cls._cheques_on_tab_visible = _visible_wrapped
