# -*- coding: utf-8 -*-
from __future__ import annotations

import functools
import json
import os
import threading
import time
from collections import deque
from datetime import datetime
from typing import Any, Callable

from gv_core_config import BASE_DIR, CARPETA_LOGS
from gv_core_logs import log_event

ARCHIVO_RENDIMIENTO_CFG = os.path.join(BASE_DIR, 'rendimiento_config.json')
ARCHIVO_RENDIMIENTO_JSON = os.path.join(BASE_DIR, 'diagnostico_rendimiento.json')


def _iso_now() -> str:
    return datetime.now().isoformat(timespec='seconds')


class PerformanceProfiler:
    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._started_at = _iso_now()
        self._t0 = time.perf_counter()
        self._seq = 0
        self._recent_events: deque[dict[str, Any]] = deque(maxlen=800)
        self._stats: dict[str, dict[str, Any]] = {}
        self._load_config()

    def _load_config(self) -> None:
        data: dict[str, Any] = {}
        try:
            with open(ARCHIVO_RENDIMIENTO_CFG, 'r', encoding='utf-8') as fh:
                obj = json.load(fh)
            if isinstance(obj, dict):
                data = obj
        except Exception:
            data = {}
        self.enabled = bool(data.get('enabled', True))
        self.min_event_ms = float(data.get('min_event_ms', 10.0) or 10.0)
        self.slow_event_ms = float(data.get('slow_event_ms', 250.0) or 250.0)
        self.max_recent = int(data.get('max_recent', 800) or 800)
        self.session_label = str(data.get('session_label') or 'sesion_actual')
        if self.max_recent != self._recent_events.maxlen:
            self._recent_events = deque(list(self._recent_events), maxlen=max(100, self.max_recent))

    def save_config(self) -> None:
        payload = {
            'enabled': bool(self.enabled),
            'min_event_ms': float(self.min_event_ms),
            'slow_event_ms': float(self.slow_event_ms),
            'max_recent': int(self.max_recent),
            'session_label': str(self.session_label or 'sesion_actual'),
            'updated_at': _iso_now(),
        }
        os.makedirs(BASE_DIR, exist_ok=True)
        with open(ARCHIVO_RENDIMIENTO_CFG, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)

    def set_enabled(self, value: bool) -> None:
        with self._lock:
            self.enabled = bool(value)
            self.save_config()

    def reset(self) -> None:
        with self._lock:
            self._started_at = _iso_now()
            self._t0 = time.perf_counter()
            self._seq = 0
            self._recent_events.clear()
            self._stats.clear()

    def record(self, name: str, elapsed_ms: float, *, category: str = 'general', extra: str = '', force: bool = False, status: str = 'ok') -> None:
        name = str(name or '').strip() or 'evento'
        elapsed_ms = float(elapsed_ms or 0.0)
        category = str(category or 'general').strip() or 'general'
        extra = str(extra or '').strip()
        status = str(status or 'ok').strip() or 'ok'
        with self._lock:
            if (not self.enabled) and (not force):
                return
            stat = self._stats.setdefault(name, {
                'name': name,
                'category': category,
                'count': 0,
                'total_ms': 0.0,
                'max_ms': 0.0,
                'avg_ms': 0.0,
                'last_ms': 0.0,
                'last_at': '',
                'slow_count': 0,
                'errors': 0,
                'last_extra': '',
            })
            stat['count'] += 1
            stat['total_ms'] += elapsed_ms
            stat['max_ms'] = max(float(stat.get('max_ms') or 0.0), elapsed_ms)
            stat['avg_ms'] = stat['total_ms'] / max(1, int(stat['count']))
            stat['last_ms'] = elapsed_ms
            stat['last_at'] = _iso_now()
            stat['last_extra'] = extra
            if elapsed_ms >= float(self.slow_event_ms):
                stat['slow_count'] += 1
            if status != 'ok':
                stat['errors'] += 1

            should_store_recent = force or elapsed_ms >= float(self.min_event_ms) or status != 'ok'
            if should_store_recent:
                self._seq += 1
                self._recent_events.append({
                    'seq': self._seq,
                    'at': stat['last_at'],
                    'name': name,
                    'category': category,
                    'elapsed_ms': round(elapsed_ms, 3),
                    'status': status,
                    'extra': extra,
                })
            if elapsed_ms >= float(self.slow_event_ms):
                try:
                    log_event('RENDIMIENTO', f'{name} tardó {elapsed_ms:.1f} ms', detalle=f'categoria={category} | estado={status} | {extra}')
                except Exception:
                    pass

    def time_block(self, name: str, *, category: str = 'general', extra: str = '', force: bool = False) -> Callable[[Callable[..., Any]], Callable[..., Any]]:
        def decorator(func: Callable[..., Any]) -> Callable[..., Any]:
            if getattr(func, '_perf_wrapped', False):
                return func

            @functools.wraps(func)
            def wrapped(*args: Any, **kwargs: Any) -> Any:
                started = time.perf_counter()
                status = 'ok'
                local_extra = extra
                try:
                    return func(*args, **kwargs)
                except Exception as exc:
                    status = f'error:{type(exc).__name__}'
                    local_extra = (f'{local_extra} | ' if local_extra else '') + str(exc)
                    raise
                finally:
                    elapsed_ms = (time.perf_counter() - started) * 1000.0
                    self.record(name, elapsed_ms, category=category, extra=local_extra, force=force, status=status)

            wrapped._perf_wrapped = True  # type: ignore[attr-defined]
            wrapped._perf_original = func  # type: ignore[attr-defined]
            return wrapped
        return decorator

    def wrap_method(self, target: Any, method_name: str, *, label: str | None = None, category: str = 'general', extra: str = '', force: bool = False) -> bool:
        current = getattr(target, method_name, None)
        if not callable(current):
            return False
        if getattr(current, '_perf_wrapped', False):
            return False
        wrapped = self.time_block(label or method_name, category=category, extra=extra, force=force)(current)
        setattr(target, method_name, wrapped)
        return True

    def summary(self, top: int = 25) -> dict[str, Any]:
        with self._lock:
            rows = [dict(v) for v in self._stats.values()]
            rows_total = sorted(rows, key=lambda x: (float(x.get('total_ms') or 0.0), float(x.get('max_ms') or 0.0)), reverse=True)
            rows_max = sorted(rows, key=lambda x: (float(x.get('max_ms') or 0.0), float(x.get('avg_ms') or 0.0)), reverse=True)
            slow_recent = [dict(r) for r in self._recent_events if float(r.get('elapsed_ms') or 0.0) >= float(self.slow_event_ms) or str(r.get('status') or '') != 'ok']
            return {
                'session_started_at': self._started_at,
                'uptime_seconds': round(time.perf_counter() - self._t0, 3),
                'enabled': bool(self.enabled),
                'min_event_ms': float(self.min_event_ms),
                'slow_event_ms': float(self.slow_event_ms),
                'tracked_functions': len(rows),
                'top_total_ms': rows_total[: max(1, int(top or 25))],
                'top_max_ms': rows_max[: max(1, int(top or 25))],
                'recent_events': list(self._recent_events),
                'recent_slow_or_errors': slow_recent[-max(1, int(top or 25)):],
            }

    def summary_text(self, top: int = 25) -> str:
        snap = self.summary(top=top)
        lines = []
        lines.append('DIAGNÓSTICO DE RENDIMIENTO')
        lines.append('')
        lines.append(f"Sesión iniciada: {snap.get('session_started_at')}")
        lines.append(f"Tiempo activa: {snap.get('uptime_seconds')} s")
        lines.append(f"Instrumentación activa: {'Sí' if snap.get('enabled') else 'No'}")
        lines.append(f"Umbral mínimo de evento: {snap.get('min_event_ms')} ms")
        lines.append(f"Umbral de evento lento: {snap.get('slow_event_ms')} ms")
        lines.append(f"Funciones medidas: {snap.get('tracked_functions')}")
        lines.append('')
        lines.append('TOP POR TIEMPO ACUMULADO')
        lines.append('')
        for row in snap.get('top_total_ms') or []:
            lines.append(
                f"- {row.get('name')}: llamadas={row.get('count')} | total={float(row.get('total_ms') or 0.0):.1f} ms | "
                f"prom={float(row.get('avg_ms') or 0.0):.1f} ms | pico={float(row.get('max_ms') or 0.0):.1f} ms | "
                f"lentas={row.get('slow_count')} | errores={row.get('errors')}"
            )
        lines.append('')
        lines.append('TOP POR PICO MÁXIMO')
        lines.append('')
        for row in snap.get('top_max_ms') or []:
            lines.append(
                f"- {row.get('name')}: pico={float(row.get('max_ms') or 0.0):.1f} ms | prom={float(row.get('avg_ms') or 0.0):.1f} ms | "
                f"llamadas={row.get('count')} | última={row.get('last_at')}"
            )
        lines.append('')
        lines.append('EVENTOS LENTOS / ERRORES RECIENTES')
        lines.append('')
        recent = list(snap.get('recent_slow_or_errors') or [])
        if not recent:
            lines.append('- No hay eventos lentos recientes por encima del umbral.')
        else:
            for ev in recent:
                extra = str(ev.get('extra') or '').strip()
                if extra:
                    extra = f' | {extra}'
                lines.append(
                    f"- {ev.get('at')} | {ev.get('name')} | {float(ev.get('elapsed_ms') or 0.0):.1f} ms | {ev.get('status')}{extra}"
                )
        return '\n'.join(lines)

    def export_json(self, path: str | None = None, *, top: int = 100) -> str:
        payload = self.summary(top=top)
        path = path or ARCHIVO_RENDIMIENTO_JSON
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
        return path

    def export_txt(self, path: str, *, top: int = 100) -> str:
        os.makedirs(os.path.dirname(path) or BASE_DIR, exist_ok=True)
        with open(path, 'w', encoding='utf-8') as fh:
            fh.write(self.summary_text(top=top))
        return path


PROFILER = PerformanceProfiler()


def profiler() -> PerformanceProfiler:
    return PROFILER
