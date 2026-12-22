# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import time
from typing import Any

from gv_core_config import APP_DIR, BASE_DIR

CARPETA_DIAGNOSTICO_TECNICO = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
CARPETA_DIAGNOSTICO_PROYECTO = os.path.join(APP_DIR, 'DIAGNOSTICO_TECNICO')
ARCHIVO_TABS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16D_PRIMER_INGRESO_TABS.txt')
ARCHIVO_TABS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16D_PRIMER_INGRESO_TABS.json')
ARCHIVO_CARGAS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16D_SEPARACION_CARGAS.txt')
ARCHIVO_CARGAS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16D_SEPARACION_CARGAS.json')
ARCHIVO_LEEME = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'LEEME_PRO16_PASO16D.txt')

TABS_PRIORIZADAS = [
    'Clientes', 'Proveedores', 'Compras', 'Resúmenes de cuenta', 'Recibos',
    'Cheques', 'Caja', 'Presupuestos', 'Facturación', 'Productos', 'Listas de precios',
]

CARGAS_DIFERIDAS = {
    'Proveedores': ['_prov_refrescar_lista'],
    'Compras': ['_compras_refrescar'],
    'Resúmenes de cuenta': ['_res_refrescar_combo_clientes'],
    'Recibos': ['_rec_refrescar_combo_clientes'],
    'Cheques': ['_cheques_refrescar'],
    'Caja': ['_caja_refrescar'],
}

def _ensure_dirs() -> None:
    for folder in (CARPETA_DIAGNOSTICO_TECNICO, CARPETA_DIAGNOSTICO_PROYECTO):
        try:
            os.makedirs(folder, exist_ok=True)
        except Exception:
            pass

def _mirror_targets(path: str) -> list[str]:
    out = []
    seen = set()
    for item in (path, os.path.join(CARPETA_DIAGNOSTICO_PROYECTO, os.path.basename(path))):
        if item not in seen:
            out.append(item)
            seen.add(item)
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
    cargas = {
        'paso': 'PRO_16 PASO 16D',
        'objetivo': 'Medir primer ingreso a tabs y separar cargas obligatorias de cargas diferidas',
        'arranque_obligatorio': [
            'creación de ventana principal',
            'login / seguridad inicial',
            'notebook principal y tabs',
            'controles mínimos visibles',
        ],
        'arranque_diferido': CARGAS_DIFERIDAS,
        'criterio': [
            'la tab debe existir desde el inicio',
            'los datos pesados se pueden poblar después o al primer ingreso',
            'si el usuario entra antes, la carga se fuerza sin cambiar reglas de negocio',
        ],
    }
    text = [
        'PRO_16 PASO 16D — Primer ingreso de tabs y separación de cargas',
        '',
        'Objetivo:',
        'medir el primer ingreso a tabs principales, guardar línea base y distinguir qué debe existir al arranque y qué puede ir diferido.',
        '',
        'Cargas obligatorias de arranque:',
        '- creación de ventana principal',
        '- login / seguridad inicial',
        '- notebook principal y tabs',
        '- controles mínimos visibles',
        '',
        'Cargas diferidas o forzables al primer ingreso:',
    ]
    for tab, methods in CARGAS_DIFERIDAS.items():
        text.append(f"- {tab}: {', '.join(methods)}")
    text.extend([
        '',
        'Regla de 16D:',
        'los warmups se escalonan para evitar ráfagas al abrir la aplicación y se registra el primer ingreso real del usuario a cada tab.',
        '',
    ])
    for path in _mirror_targets(ARCHIVO_CARGAS_TXT):
        _write_text(path, '\n'.join(text))
    for path in _mirror_targets(ARCHIVO_CARGAS_JSON):
        _write_json(path, cargas)
    tabs_payload = {
        'paso': 'PRO_16 PASO 16D',
        'tabs_priorizadas': TABS_PRIORIZADAS,
        'campos_runtime': [
            'tab', 'first_enter_elapsed_ms', 'warmups_forzados', 'warmups_pendientes', 'source',
        ],
    }
    tabs_text = '\n'.join([
        'PRO_16 PASO 16D — Primer ingreso a tabs',
        '',
        'Este archivo queda preparado para completarse con tiempos reales durante uso del sistema.',
        'Cada primera entrada a una tab principal queda registrada en runtime y luego resumida en JSON/TXT.',
        '',
    ])
    for path in _mirror_targets(ARCHIVO_TABS_TXT):
        _write_text(path, tabs_text)
    for path in _mirror_targets(ARCHIVO_TABS_JSON):
        _write_json(path, tabs_payload)
    for path in _mirror_targets(ARCHIVO_LEEME):
        _write_text(path, 'PRO_16 PASO 16D\n\nSe agrega medición de primer ingreso a tabs y escalonado de warmups.\n')

def _append_runtime_summary(instance: Any) -> None:
    state = object.__getattribute__(instance, '__dict__')
    payload = {
        'paso': 'PRO_16 PASO 16D',
        'boot_started_at': state.get('_pro16d_boot_started_at_epoch'),
        'tabs': [],
    }
    entries = dict(state.get('_pro16d_first_tab_entries', {}) or {})
    warmup_done = set(state.get('_pro16c_warmup_done', set()) or set())
    warmup_meta = dict(state.get('_pro16d_warmup_meta', {}) or {})
    lines = [
        'PRO_16 PASO 16D — Primer ingreso a tabs (runtime)',
        '',
    ]
    for tab in sorted(entries.keys()):
        data = dict(entries.get(tab) or {})
        payload['tabs'].append(data)
        lines.append(
            f"- {tab}: first_enter_elapsed_ms={data.get('first_enter_elapsed_ms')} | warmups_pendientes={data.get('warmups_pendientes')} | warmups_forzados={data.get('warmups_forzados')} | source={data.get('source')}"
        )
    if warmup_meta:
        lines.extend(['', 'Warmups programados:'])
        for key, meta in sorted(warmup_meta.items()):
            lines.append(
                f"- {key}: order={meta.get('order_index')} | requested_delay_ms={meta.get('requested_delay_ms')} | scheduled_delay_ms={meta.get('scheduled_delay_ms')} | ejecutado={'si' if key in warmup_done else 'no'}"
            )
    text = '\n'.join(lines) + '\n'
    for path in _mirror_targets(ARCHIVO_TABS_TXT):
        _write_text(path, text)
    for path in _mirror_targets(ARCHIVO_TABS_JSON):
        _write_json(path, payload)

def instalar_optimizacion_tabs_pro16d(cls: Any, *, diagnostico: Any | None = None) -> bool:
    if cls is None:
        return False
    if bool(getattr(cls, '_pro16d_tabs_instalado', False)):
        return False
    setattr(cls, '_pro16d_tabs_instalado', True)
    _emit_static_files()

    original_init = getattr(cls, '__init__', None)
    if callable(original_init) and not bool(getattr(original_init, '_pro16d_wrapped', False)):
        def _init_pro16d(self: Any, *args: Any, **kwargs: Any):
            state = object.__getattribute__(self, '__dict__')
            state['_pro16d_boot_started_at_epoch'] = time.time()
            state['_pro16d_boot_started_at'] = time.perf_counter()
            state['_pro16d_first_tab_entries'] = {}
            return original_init(self, *args, **kwargs)
        _init_pro16d._pro16d_wrapped = True  # type: ignore[attr-defined]
        cls.__init__ = _init_pro16d

    original_tab_changed = getattr(cls, '_on_notebook_tab_changed', None)
    if callable(original_tab_changed) and not bool(getattr(original_tab_changed, '_pro16d_wrapped', False)):
        def _tab_changed_pro16d(self: Any, *args: Any, **kwargs: Any):
            result = original_tab_changed(self, *args, **kwargs)
            try:
                state = object.__getattribute__(self, '__dict__')
                nb = getattr(self, 'notebook', None)
                selected = nb.select() if nb is not None else None
                tab_text = str(nb.tab(selected, 'text') or '').strip() if nb is not None and selected else ''
                if not tab_text:
                    return result
                first_entries = state.setdefault('_pro16d_first_tab_entries', {})
                if tab_text not in first_entries:
                    done = set(state.get('_pro16c_warmup_done', set()) or set())
                    labels = dict(state.get('_pro16c_warmup_labels', {}) or {})
                    expected = set(CARGAS_DIFERIDAS.get(tab_text, []))
                    pending = [key for key in labels.keys() if key in expected]
                    forced = [key for key in pending if key not in done]
                    elapsed_ms = round((time.perf_counter() - float(state.get('_pro16d_boot_started_at') or time.perf_counter())) * 1000.0, 3)
                    entry = {
                        'tab': tab_text,
                        'first_enter_elapsed_ms': elapsed_ms,
                        'warmups_pendientes': [key for key in pending if key not in done],
                        'warmups_forzados': forced,
                        'source': 'tab_selected',
                    }
                    first_entries[tab_text] = entry
                    if diagnostico is not None:
                        try:
                            diagnostico.record_event(
                                f"pro16d_first_entry_{tab_text.lower().replace(' ', '_')}",
                                elapsed_ms,
                                category='ui_tabs',
                                detail=f"tab={tab_text} | warmups_pendientes={entry['warmups_pendientes']} | warmups_forzados={forced}",
                                force=True,
                                source='pro16d',
                            )
                        except Exception:
                            pass
                    try:
                        if diagnostico is not None:
                            self.after(300, lambda: diagnostico.emit_runtime_snapshot(reason=f'pro16d_first_entry_{tab_text}'))
                    except Exception:
                        pass
                    _append_runtime_summary(self)
            except Exception:
                pass
            return result
        _tab_changed_pro16d._pro16d_wrapped = True  # type: ignore[attr-defined]
        cls._on_notebook_tab_changed = _tab_changed_pro16d

    return True
