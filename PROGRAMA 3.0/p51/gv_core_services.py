# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import datetime as _dt
import json
import os
import threading
import re
import uuid
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from gv_core_config import ARCHIVO_DB_CHEQUES, ARCHIVO_DB_CHEQUES_PROPIOS, CARPETA_DB_CHEQUES
from gv_core_utils import es_forma_cheque, hoy_str, solo_digitos, sanitize_name, hoy_ymd, safe_float, parse_fecha_ddmmyyyy
from gv_core_logs import log_event
from gv_core_fiscal import _cli_key_for_record, _prov_key_for_record


def _current_sync_user(app) -> str:
    try:
        return str((getattr(app, 'usuario_actual', None) or {}).get('usuario') or '').strip()
    except Exception:
        return ''


def _touch_operational_sync(app, domain: str, detail: str = '') -> None:
    domain_key = str(domain or '').strip().lower() or 'general'
    backend = getattr(app, 'data_backend', None)
    if backend is None or not hasattr(backend, 'load_collection') or not hasattr(backend, 'save_collection'):
        return
    try:
        payload = backend.load_collection('sincronizacion_operativa', {'_meta': {'version': 1}, 'dominios': {}})
    except Exception:
        payload = {'_meta': {'version': 1}, 'dominios': {}}
    payload = dict(payload or {}) if isinstance(payload, dict) else {'_meta': {'version': 1}, 'dominios': {}}
    meta = dict(payload.get('_meta') or {})
    meta.setdefault('version', 1)
    dominios = dict(payload.get('dominios') or {})
    dominios[domain_key] = {
        'updated_at': _dt.datetime.now().isoformat(timespec='seconds'),
        'detail': str(detail or '').strip(),
        'user': _current_sync_user(app),
        'host': str(getattr(getattr(backend, 'config', None), 'host', '') or '').strip(),
    }
    payload['_meta'] = meta
    payload['dominios'] = dominios
    try:
        backend.save_collection('sincronizacion_operativa', payload)
        try:
            if hasattr(app, '_pro16_cheques_sync_mark_local'):
                app._pro16_cheques_sync_mark_local(domain_key, dominios.get(domain_key) or {})
        except Exception:
            pass
    except Exception:
        pass



def _fmt_bytes(size: int) -> str:
    try:
        size = int(size or 0)
    except Exception:
        size = 0
    units = ["B", "KB", "MB", "GB"]
    value = float(size)
    idx = 0
    while value >= 1024 and idx < len(units) - 1:
        value /= 1024.0
        idx += 1
    return f"{value:.1f} {units[idx]}"


def format_integrity_result(result: dict[str, Any]) -> str:
    lines = [f"Resultado general: {'OK' if result.get('ok') else 'CON OBSERVACIONES'}", ""]
    for row in result.get('checks', []):
        if row.get('ok'):
            lines.append(f"- {row.get('collection')}: OK | tipo={row.get('actual')} | count={row.get('count', 0)}")
        else:
            detail = row.get('error') or (f"esperado={row.get('expected')} actual={row.get('actual')}")
            lines.append(f"- {row.get('collection')}: ERROR | {detail}")
    return "\n".join(lines)


def format_legacy_compare(data: dict[str, Any]) -> str:
    lines = [
        f"Generado: {data.get('generated_at', '')}",
        f"Modo activo: {data.get('mode', '')}",
        "",
    ]
    rows = data.get('rows', []) or []
    if not rows:
        lines.append('No hay colecciones para comparar.')
        return "\n".join(lines)
    for row in rows:
        lines.append(
            f"- {row.get('collection')}: backend={row.get('backend_count', 0)} ({row.get('backend_type', '-')}) | "
            f"json={row.get('json_count', 0)} ({row.get('json_type', '-')}) | "
            f"mismo_tipo={'sí' if row.get('same_type') else 'no'} | mismo_count={'sí' if row.get('same_count') else 'no'}"
        )
        if row.get('json_path'):
            lines.append(f"  JSON: {row.get('json_path')}")
        if row.get('warning'):
            lines.append(f"  Aviso: {row.get('warning')}")
    return "\n".join(lines)


def format_health_check(data: dict[str, Any]) -> str:
    st = data.get('status', {}) or {}
    lines = [
        'CHEQUEO COMPLETO DEL BACKEND',
        '=' * 40,
        f"Generado: {data.get('generated_at', '')}",
        f"Resultado general: {'OK' if data.get('ok') else 'CON OBSERVACIONES'}",
        '',
        'ESTADO',
        '-' * 40,
        f"Modo configurado: {st.get('configured_mode', '')}",
        f"Modo activo: {st.get('mode', '')}",
        f"Driver PostgreSQL: {st.get('postgres_driver') or 'no instalado'}",
        f"Runtime error: {st.get('runtime_error') or '(sin error)'}",
        '',
        'COLECCIONES',
        '-' * 40,
    ]
    for name, info in (st.get('collections') or {}).items():
        lines.append(f"- {name}: modo={info.get('mode', '')} count={info.get('count', 0)} path={info.get('path', '')}")

    lines.extend(['', 'INTEGRIDAD', '-' * 40, format_integrity_result(data.get('integrity', {}) or {})])

    lines.extend(['', 'COMPARACIÓN CONTRA JSON LEGACY', '-' * 40, format_legacy_compare(data.get('legacy_compare', {}) or {})])

    log_summary = data.get('logs_summary', {}) or {}
    lines.extend([
        '', 'LOGS', '-' * 40,
        f"Archivos considerados: {log_summary.get('files', 0)}",
        f"Tamaño total: {_fmt_bytes(log_summary.get('total_size', 0))}",
    ])
    for ext, info in sorted((log_summary.get('by_extension') or {}).items()):
        lines.append(f"- {ext}: {info.get('count', 0)} archivo(s), {_fmt_bytes(info.get('size', 0))}")

    recommendations = data.get('recommendations', []) or []
    if recommendations:
        lines.extend(['', 'RECOMENDACIONES', '-' * 40])
        for item in recommendations:
            lines.append(f"- {item}")

    warnings = data.get('warnings', []) or []
    if warnings:
        lines.extend(['', 'AVISOS', '-' * 40])
        for item in warnings:
            lines.append(f"- {item}")

    return "\n".join(lines)


def json_pretty(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)


# ============================================================
# PRO_05 Paso 5H - servicios internos UI fina / lógica sensible
# ============================================================


def _svc_trace(app, accion: str, etapa: str, detalle: str = '') -> None:
    try:
        log_event('RECIBOS_TRACE', f'{accion}::{etapa}', detalle=detalle)
    except Exception:
        pass
    # Tk solo se consulta desde el hilo principal. Los servicios que corren
    # en segundo plano registran sus trazas sin tocar widgets.
    try:
        if threading.current_thread() is threading.main_thread() and hasattr(app, 'update_idletasks'):
            app.update_idletasks()
    except Exception:
        pass


def _is_postgres_mode(app) -> bool:
    try:
        backend = getattr(app, 'data_backend', None)
        mode = str(getattr(backend, 'mode', '') or '')
        if not mode and hasattr(app, '_data_backend_status'):
            st = app._data_backend_status() or {}
            mode = str(st.get('mode', '') or '')
        return mode.strip().lower() == 'postgres'
    except Exception:
        return False


def _restore_after_service_error(app, snapshots: dict[str, Any]) -> None:
    snapshots = snapshots or {}
    if snapshots:
        _restore_state(app, snapshots)
        return
    if _is_postgres_mode(app) and hasattr(app, '_data_backend_reload_app_data'):
        try:
            app._data_backend_reload_app_data()
        except Exception:
            pass


def _stable_client_key(value: Any) -> str:
    return str(value or '').strip()




def _canonical_client_key(app, sel_norm: str, cliente: dict | None = None) -> str:
    """Devuelve la clave estable real del cliente. Para clientes sin CUIT usa _uid."""
    key = _stable_client_key(sel_norm)
    try:
        if cliente is not None and hasattr(app, '_cli_key_for_record'):
            ckey = _stable_client_key(app._cli_key_for_record(cliente, ensure=True))
            if ckey:
                return ckey
    except Exception:
        pass
    return key


def _merge_cliente_payload(old, new):
    """Mezcla defensiva de datos al migrar claves de cliente sin CUIT / claves viejas."""
    if old is None:
        return new
    if new is None:
        return old
    if isinstance(old, list) and isinstance(new, list):
        return list(new) + [copy.deepcopy(x) for x in old]
    if isinstance(old, dict) and isinstance(new, dict):
        merged = copy.deepcopy(new)
        # Objetos de cuenta corriente: sumar saldo_base y concatenar items/stmts sin pisar metadata.
        for k, v in old.items():
            if k in ('items', 'stmts') and isinstance(v, list):
                merged.setdefault(k, [])
                if isinstance(merged.get(k), list):
                    # Evitar duplicados groseros por id/num cuando existan.
                    seen = set()
                    for row in merged.get(k, []) or []:
                        if isinstance(row, dict):
                            ident = (k, str(row.get('id') if k == 'items' else row.get('num')), str(row.get('fecha', '')))
                        else:
                            ident = (k, repr(row))
                        seen.add(ident)
                    for row in v:
                        if isinstance(row, dict):
                            ident = (k, str(row.get('id') if k == 'items' else row.get('num')), str(row.get('fecha', '')))
                        else:
                            ident = (k, repr(row))
                        if ident not in seen:
                            merged[k].append(copy.deepcopy(row))
                            seen.add(ident)
                continue
            if k == 'saldo_base':
                try:
                    merged[k] = float(merged.get(k, 0.0) or 0.0) + float(v or 0.0)
                except Exception:
                    merged.setdefault(k, v)
                continue
            merged.setdefault(k, copy.deepcopy(v))
        return merged
    return new


def _migrate_cliente_key_in_memory(app, old_key: str, new_key: str) -> None:
    old_key = _stable_client_key(old_key)
    new_key = _stable_client_key(new_key)
    if not old_key or not new_key or old_key == new_key:
        return
    for attr in ('resumenes', 'recibos', 'facturas'):
        try:
            root = getattr(app, attr, None)
            if not isinstance(root, dict):
                continue
            clientes = root.setdefault('clientes', {})
            if old_key not in clientes:
                continue
            old_val = clientes.pop(old_key, None)
            if new_key in clientes:
                clientes[new_key] = _merge_cliente_payload(old_val, clientes.get(new_key))
            else:
                clientes[new_key] = old_val
        except Exception:
            pass


def _recibo_item_total_bruto(obj: dict | None, item: dict | None) -> float:
    obj = obj if isinstance(obj, dict) else {}
    item = item if isinstance(item, dict) else {}
    try:
        base = float(item.get('monto', 0.0) or 0.0)
    except Exception:
        base = 0.0
    try:
        iva = item.get('iva_pct', obj.get('iva_pct', 0.0))
        iva = float(obj.get('iva_pct', 0.0) if iva in (None, '') else iva)
    except Exception:
        iva = 0.0
    return round(float(base) * (1.0 + float(iva) / 100.0), 2)


def _recibo_item_pagado_monto(item: dict | None) -> float:
    item = item if isinstance(item, dict) else {}
    pagos_raw = item.get('pagos_recibos', None)
    if pagos_raw is None:
        pagos_raw = item.get('pagos_parciales', None)
    if isinstance(pagos_raw, list):
        total = 0.0
        try:
            for p in pagos_raw:
                if isinstance(p, dict):
                    total += float(p.get('monto', 0.0) or 0.0)
        except Exception:
            pass
        return round(max(0.0, float(total or 0.0)), 2)
    total = 0.0
    for k in ('monto_pagado', 'pagado_monto', 'importe_pagado'):
        try:
            v = item.get(k, None)
            if v not in (None, ''):
                total = max(float(total), float(v or 0.0))
        except Exception:
            pass
    return round(max(0.0, float(total or 0.0)), 2)


def _recibo_item_pendiente_monto(obj: dict | None, item: dict | None) -> float:
    item = item if isinstance(item, dict) else {}
    total = _recibo_item_total_bruto(obj, item)
    if bool(item.get('paid', False)):
        return 0.0
    return round(max(0.0, float(total) - _recibo_item_pagado_monto(item)), 2)


def _recibo_selected_item_refs(app, cuit_norm: str, seleccion: list | None, *, only_open: bool | None = None) -> list[tuple[int, dict]]:
    """Devuelve ítems reales del resumen seleccionados, en orden de selección, sin duplicar."""
    cuit_norm = _stable_client_key(cuit_norm)
    if not cuit_norm or not seleccion:
        return []
    try:
        obj = app._res_get_obj(cuit_norm)
    except Exception:
        return []
    items = list((obj or {}).get('items', []) or []) if isinstance(obj, dict) else []
    if not items:
        return []

    def _norm_doc_value(value):
        try:
            txt = str(value or '').strip()
        except Exception:
            txt = ''
        if not txt:
            return ''
        compact = re.sub(r'\s+', ' ', txt).strip().upper()
        digits = re.sub(r'\D+', '', compact)
        if digits and digits == re.sub(r'\D+', '', compact) and '-' not in compact:
            try:
                return str(int(digits))
            except Exception:
                return digits.lstrip('0') or '0'
        return compact

    def _doc_key(tipo, numero):
        return (str(tipo or '').strip().upper(), _norm_doc_value(numero))

    selected = []
    used = set()

    def _add_idx(idx):
        try:
            idx = int(idx)
        except Exception:
            return
        if idx < 0 or idx >= len(items) or idx in used:
            return
        it = items[idx]
        if not isinstance(it, dict):
            return
        if only_open is True and it.get('stmt_num') not in (None, '', 0, '0'):
            return
        if only_open is False and it.get('stmt_num') in (None, '', 0, '0'):
            return
        selected.append((idx, it))
        used.add(idx)

    def _find_by_id(iid):
        try:
            iid = int(iid)
        except Exception:
            return None
        for idx, it in enumerate(items):
            try:
                if int((it or {}).get('id')) == iid:
                    return idx
            except Exception:
                continue
        return None

    def _find_by_docs(r):
        docs = set()
        try:
            docs.add(_doc_key((r or {}).get('tipo'), (r or {}).get('numero')))
        except Exception:
            pass
        try:
            if (r or {}).get('factura'):
                docs.add(_doc_key('FACTURA', (r or {}).get('factura')))
            if (r or {}).get('orden'):
                docs.add(_doc_key('ORDEN/REMITO', (r or {}).get('orden')))
        except Exception:
            pass
        try:
            for ref in list((r or {}).get('display_refs') or []):
                if isinstance(ref, dict):
                    docs.add(_doc_key(ref.get('tipo'), ref.get('numero')))
        except Exception:
            pass
        docs = {d for d in docs if d and d[1]}
        if not docs:
            return None
        for idx, it in enumerate(items):
            if idx in used or not isinstance(it, dict):
                continue
            fac_key = _doc_key('FACTURA', it.get('factura'))
            ord_key = _doc_key('ORDEN/REMITO', it.get('orden'))
            if fac_key in docs or ord_key in docs:
                return idx
        return None

    for r in seleccion or []:
        if not isinstance(r, dict):
            continue
        added = False
        for iid in list(r.get('item_ids') or []):
            idx = _find_by_id(iid)
            if idx is not None:
                _add_idx(idx); added = True
        if not added and r.get('item_id') not in (None, ''):
            idx = _find_by_id(r.get('item_id'))
            if idx is not None:
                _add_idx(idx); added = True
        if not added and r.get('_row_index') not in (None, ''):
            _add_idx(r.get('_row_index')); added = True
        if not added:
            idx = _find_by_docs(r)
            if idx is not None:
                _add_idx(idx)
    return selected

def _snapshot_domain_state(app, *, sel_norm: str | None = None, recibos: bool = False, resumenes: bool = False, caja: bool = False, proveedores: bool = False) -> dict[str, Any]:
    """Snapshot liviano para no congelar la UI copiando todas las colecciones.

    En recibos y resúmenes solo se copia el cliente afectado + _meta.
    Caja se copia completa porque normalmente es bastante más chica.
    Proveedores se copia completa porque se usa para rollback de operaciones críticas.
    """
    out: dict[str, Any] = {}
    cli = _stable_client_key(sel_norm) if sel_norm else ''

    if recibos:
        root = getattr(app, 'recibos', {}) or {}
        clientes = root.get('clientes', {}) if isinstance(root, dict) else {}
        out['recibos'] = {
            '_meta': copy.deepcopy(root.get('_meta', {})),
            'cliente_key': cli,
            'cliente_exists': bool(cli and cli in clientes),
            'cliente_data': copy.deepcopy(clientes.get(cli, [])) if cli else [],
        }

    if resumenes:
        root = getattr(app, 'resumenes', {}) or {}
        clientes = root.get('clientes', {}) if isinstance(root, dict) else {}
        out['resumenes'] = {
            '_meta': copy.deepcopy(root.get('_meta', {})),
            'cliente_key': cli,
            'cliente_exists': bool(cli and cli in clientes),
            'cliente_data': copy.deepcopy(clientes.get(cli, {})) if cli else {},
        }

    if caja:
        out['caja'] = copy.deepcopy(getattr(app, 'caja', {}))

    if proveedores:
        out['proveedores'] = copy.deepcopy(getattr(app, 'provdb', {}))

    return out


def _restore_state(app, snapshots: dict[str, Any]) -> None:
    snapshots = snapshots or {}

    rec_snap = snapshots.get('recibos')
    if rec_snap is not None:
        app.recibos.setdefault('clientes', {})
        app.recibos['_meta'] = copy.deepcopy(rec_snap.get('_meta', {}))
        cli = rec_snap.get('cliente_key', '')
        if cli:
            if rec_snap.get('cliente_exists'):
                app.recibos['clientes'][cli] = copy.deepcopy(rec_snap.get('cliente_data', []))
            else:
                app.recibos['clientes'].pop(cli, None)

    res_snap = snapshots.get('resumenes')
    if res_snap is not None:
        app.resumenes.setdefault('clientes', {})
        app.resumenes['_meta'] = copy.deepcopy(res_snap.get('_meta', {}))
        cli = res_snap.get('cliente_key', '')
        if cli:
            if res_snap.get('cliente_exists'):
                app.resumenes['clientes'][cli] = copy.deepcopy(res_snap.get('cliente_data', {}))
            else:
                app.resumenes['clientes'].pop(cli, None)

    if 'caja' in snapshots:
        app.caja = copy.deepcopy(snapshots.get('caja', {}))

    if 'proveedores' in snapshots:
        app.provdb = copy.deepcopy(snapshots.get('proveedores', {}))


def _collection_payload_for_persist(app, collection_name: str, sel_norm: str | None = None):
    data = getattr(app, collection_name)
    if not _is_postgres_mode(app):
        return data
    if collection_name in ('recibos', 'resumenes'):
        root = data or {}
        clientes = dict(root.get('clientes', {}) or {})
        key = _stable_client_key(sel_norm)
        return {
            '__op__': 'client_patch',
            'collection_name': collection_name,
            'client_key': key,
            'client_value': copy.deepcopy(clientes.get(key, [] if collection_name == 'recibos' else {})),
            '_meta': copy.deepcopy(dict(root.get('_meta', {}) or {})),
        }
    return data


def _run_ui_callback(app, callback, *args, use_after_idle: bool = True) -> bool:
    try:
        fn = callback
        if isinstance(callback, str):
            fn = getattr(app, callback, None)
        if not callable(fn):
            return False
        if use_after_idle and hasattr(app, 'after_idle'):
            try:
                app.after_idle(fn, *args)
                return True
            except Exception:
                pass
        fn(*args)
        return True
    except Exception:
        return False


_UI_REFRESH_DOMAIN_CALLBACKS = {
    'caja': ('_caja_refrescar',),
    'cheques': ('_cheques_refrescar',),
    'cheques_propios': ('_cp_refrescar',),
    'compras': ('_compras_refrescar',),
    'facturacion': ('_fac_load_hist',),
    'productos': ('_productos_refrescar',),
}


def _refresh_ui_domains(app, *domains: str, prov_norm: str | None = None, selected_idx: int | None = None) -> None:
    seen: set[str] = set()
    for raw_domain in domains:
        domain = str(raw_domain or '').strip().lower()
        if not domain or domain in seen:
            continue
        seen.add(domain)

        if domain == 'proveedores':
            _run_ui_callback(app, '_prov_refrescar_lista')
            try:
                prov_norm_local = str(prov_norm or '').strip()
                prov_norm_digits = solo_digitos(prov_norm_local)
                current_sel = str(getattr(app, 'prov_sel_norm', '') or '').strip()
                if prov_norm_local and (current_sel == prov_norm_local or (prov_norm_digits and solo_digitos(current_sel) == prov_norm_digits)):
                    _run_ui_callback(app, '_prov_refrescar_detalle')
            except Exception:
                pass
            continue

        if domain == 'listas':
            _refresh_listas_ui(app, selected_idx=selected_idx)
            continue

        for callback_name in _UI_REFRESH_DOMAIN_CALLBACKS.get(domain, ()):
            _run_ui_callback(app, callback_name)


def _refresh_caja_ui(app) -> None:
    _refresh_ui_domains(app, 'caja')



def _refresh_cheques_ui(app) -> None:
    _refresh_ui_domains(app, 'cheques')



def _refresh_cheques_propios_ui(app) -> None:
    _refresh_ui_domains(app, 'cheques_propios')



def _refresh_proveedores_ui(app, prov_norm: str | None = None) -> None:
    _refresh_ui_domains(app, 'proveedores', prov_norm=prov_norm)


def _excel_read_row_dict(xlsx_path: str, rownum: int) -> dict[str, Any]:
    wb = load_workbook(xlsx_path)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    out: dict[str, Any] = {}
    for i, h in enumerate(headers, start=1):
        if not h:
            continue
        out[h] = str(ws.cell(row=rownum, column=i).value or '').strip()
    return out


def _excel_ensure_col(ws, headers: list[str], name: str) -> int:
    u = str(name or '').strip().upper()
    if u not in headers:
        headers.append(u)
        ws.cell(row=1, column=len(headers)).value = u
    return headers.index(u) + 1


CHEQUE_UID_FIELD = 'CHEQUE_UID'


def _normalize_cheque_uid(value: Any) -> str:
    return str(value or '').strip().upper()


def new_cheque_uid(*, propios: bool = False) -> str:
    prefix = 'CHP' if propios else 'CHT'
    return f"{prefix}-{_dt.datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:10].upper()}"


def ensure_cheques_workbook_ids(path: str, *, propios: bool = False) -> int:
    path = str(path or '').strip()
    if not path or not os.path.exists(path):
        return 0
    wb = load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    col_uid = _excel_ensure_col(ws, headers, CHEQUE_UID_FIELD)
    changed = 0
    for rownum in range(2, ws.max_row + 1):
        uid = _normalize_cheque_uid(ws.cell(row=rownum, column=col_uid).value)
        if uid:
            continue
        ws.cell(row=rownum, column=col_uid).value = new_cheque_uid(propios=propios)
        changed += 1
    if changed:
        wb.save(path)
    return changed


def resolve_cheque_rownum_by_uid(path: str, *, cheque_uid: str = '', rownum: int | None = None) -> int:
    uid = _normalize_cheque_uid(cheque_uid)

    # V118R: compatibilidad con filas antiguas o lecturas blindadas.
    # Cuando un Excel viejo todavía no pudo persistir CHEQUE_UID, la UI puede usar
    # identificadores temporales CHT-ROW-12 / CHP-ROW-12. En ese caso la fila real
    # sigue siendo el número final.
    fallback_rownum = 0
    for prefix in ('CHT-ROW-', 'CHP-ROW-'):
        if uid.startswith(prefix):
            try:
                fallback_rownum = int(uid[len(prefix):] or 0)
            except Exception:
                fallback_rownum = 0
            break

    if uid and not fallback_rownum and path and os.path.exists(path):
        try:
            wb = load_workbook(path, data_only=True)
            ws = wb.active
            headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
            if CHEQUE_UID_FIELD in headers:
                col_uid = headers.index(CHEQUE_UID_FIELD) + 1
                for rr in range(2, ws.max_row + 1):
                    if _normalize_cheque_uid(ws.cell(row=rr, column=col_uid).value) == uid:
                        return rr
        except Exception:
            pass

    if fallback_rownum > 0:
        return fallback_rownum

    try:
        return int(rownum or 0)
    except Exception:
        return 0


def _decorate_cheque_runtime_row(row: dict[str, Any] | None, *, rownum: int, propios: bool = False) -> dict[str, Any]:
    data = dict(row or {})
    data['_ROW'] = int(rownum or data.get('_ROW', 0) or 0)
    uid = _normalize_cheque_uid(data.get(CHEQUE_UID_FIELD) or data.get('cheque_uid'))
    if not uid:
        uid = f"{'CHP' if propios else 'CHT'}-ROW-{int(data.get('_ROW', 0) or 0)}"
    data[CHEQUE_UID_FIELD] = uid
    data['cheque_uid'] = uid
    return data


def _fill_terceros_por_estado(estado: str):
    est = (estado or '').strip().upper()
    if est == 'COBRADO':
        return PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    if est == 'PENDIENTE':
        return PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    if est == 'RECHAZADO':
        return PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    if est == 'CEDIDO A':
        return PatternFill(start_color='9DC3E6', end_color='9DC3E6', fill_type='solid')
    return None


def _fill_propios_por_estado(estado: str):
    est = (estado or '').strip().upper()
    if est == 'PAGADO':
        return PatternFill(start_color='006400', end_color='006400', fill_type='solid')
    if est == 'RECHAZADO':
        return PatternFill(start_color='8B0000', end_color='8B0000', fill_type='solid')
    return PatternFill()


def _apply_fill_entire_row(ws, rownum: int, headers: list[str], fill) -> None:
    if fill is None:
        return
    for c in range(1, len(headers) + 1):
        ws.cell(row=rownum, column=c).fill = fill


def _excel_upsert_row_dict(xlsx_path: str, rownum: int, row: dict[str, Any] | None, *, propios: bool = False, insert: bool = False) -> int:
    if not xlsx_path or not os.path.exists(xlsx_path):
        raise FileNotFoundError(xlsx_path or '')
    wb = load_workbook(xlsx_path)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    row = dict(row or {})
    if insert:
        ws.insert_rows(rownum, 1)
    estado_key = 'ESTADO'
    uid_keep = _normalize_cheque_uid(row.get(CHEQUE_UID_FIELD) or row.get('cheque_uid'))
    if uid_keep:
        row[CHEQUE_UID_FIELD] = uid_keep
    elif rownum > 1:
        row[CHEQUE_UID_FIELD] = new_cheque_uid(propios=propios)
    for name, value in row.items():
        key = str(name or '').strip().upper()
        if not key or key.startswith('_'):
            continue
        ws.cell(row=rownum, column=_excel_ensure_col(ws, headers, key)).value = value
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    estado = str(row.get(estado_key, '') or '').strip().upper()
    fill = _fill_propios_por_estado(estado) if propios else _fill_terceros_por_estado(estado)
    _apply_fill_entire_row(ws, rownum, headers, fill)
    wb.save(xlsx_path)
    return int(rownum)


def _restore_service_snapshots(app, snapshots: dict[str, Any], *, refresh_prov: str = '', refresh_cliente: str = '') -> None:
    snapshots = snapshots or {}
    if not snapshots:
        return
    _restore_state(app, snapshots)
    payloads: dict[str, Any] = {}
    if 'proveedores' in snapshots:
        payloads['proveedores'] = copy.deepcopy(getattr(app, 'provdb', {}) or {})
    rec_snap = snapshots.get('recibos')
    if rec_snap is not None:
        payloads['recibos'] = _collection_payload_for_persist(app, 'recibos', rec_snap.get('cliente_key', ''))
    res_snap = snapshots.get('resumenes')
    if res_snap is not None:
        payloads['resumenes'] = _collection_payload_for_persist(app, 'resumenes', res_snap.get('cliente_key', ''))
    if 'caja' in snapshots:
        payloads['caja'] = copy.deepcopy(getattr(app, 'caja', {}) or {})
    if payloads:
        _persist_payloads(app, payloads)
    try:
        _refresh_cheques_ui(app)
    except Exception:
        pass
    try:
        _refresh_cheques_propios_ui(app)
    except Exception:
        pass
    if 'proveedores' in snapshots:
        try:
            _refresh_proveedores_ui(app, refresh_prov)
        except Exception:
            pass
    if rec_snap is not None or res_snap is not None:
        try:
            if hasattr(app, '_rec_cargar_historial'):
                app._rec_cargar_historial()
        except Exception:
            pass
        try:
            sel = str(refresh_cliente or getattr(app, 'res_sel_norm', '') or '').strip()
            if sel and hasattr(app, '_res_refresh_all') and str(getattr(app, 'res_sel_norm', '') or '').strip() == sel:
                app._res_refresh_all()
        except Exception:
            pass


def _refresh_compras_ui(app) -> None:
    _refresh_ui_domains(app, 'compras')



def _refresh_facturacion_ui(app) -> None:
    _refresh_ui_domains(app, 'facturacion')


def _refresh_listas_ui(app, selected_idx: int | None = None) -> None:
    try:
        invalidar = getattr(app, '_listas_invalidar_cache_global', None)
        if callable(invalidar):
            invalidar()
    except Exception:
        pass
    try:
        renderer = getattr(app, '_render_listas_tabs', None)
        if callable(renderer):
            renderer()
    except Exception:
        pass
    try:
        tabs = list(app.nb_listas.tabs()) if hasattr(app, 'nb_listas') else []
    except Exception:
        tabs = []
    if tabs:
        idx = selected_idx
        if idx is None:
            try:
                idx = app._listas_current_index()
            except Exception:
                idx = 0
        try:
            idx = int(idx if idx is not None else 0)
        except Exception:
            idx = 0
        if idx < 0:
            idx = 0
        if idx >= len(tabs):
            idx = len(tabs) - 1
        try:
            app.nb_listas.select(tabs[idx])
        except Exception:
            pass
    try:
        changer = getattr(app, '_listas_on_change_tab', None)
        if callable(changer):
            changer()
            return
    except Exception:
        pass
    try:
        current = getattr(app, '_listas_render_actual', None)
        if callable(current):
            current()
    except Exception:
        pass


def _persist_payloads(app, payloads: dict[str, Any]):
    payloads = payloads or {}
    if hasattr(app, '_repo_save_many'):
        result = app._repo_save_many(payloads)
    else:
        saved = []
        for name, data in payloads.items():
            saver = getattr(app, f'_repo_save_{name}', None)
            if saver is None:
                raise AttributeError(f'No existe _repo_save_{name}')
            saver(data)
            saved.append(name)
        result = {'saved': saved, 'mode': 'legacy'}
    if 'caja' in payloads:
        _refresh_ui_domains(app, 'caja')
    return result

def _persist_app_attr_with_snapshot(app, attr_name: str, *, payload_name: str | None = None, snapshot: Any = None, payload: Any = None):
    payload_name = str(payload_name or attr_name)
    payload_value = getattr(app, attr_name) if payload is None else payload
    try:
        return _persist_payloads(app, {payload_name: payload_value})
    except Exception:
        if snapshot is not None:
            try:
                setattr(app, attr_name, snapshot)
            except Exception:
                pass
        raise


def _persist_and_refresh(app, attr_name: str, *, payload_name: str | None = None, snapshot: Any = None, payload: Any = None, refresh_domains: tuple[str, ...] = (), selected_idx: int | None = None, prov_norm: str | None = None):
    result = _persist_app_attr_with_snapshot(
        app,
        attr_name,
        payload_name=payload_name,
        snapshot=snapshot,
        payload=payload,
    )
    if refresh_domains:
        _refresh_ui_domains(app, *refresh_domains, selected_idx=selected_idx, prov_norm=prov_norm)
    return result


_SERVICE_PERSIST_RULES = {
    'listas': {'attr_name': 'listas', 'refresh_domains': ('listas',)},
    'facturacion': {'attr_name': 'facturas', 'refresh_domains': ('facturacion',)},
    'compras': {'attr_name': 'compras', 'refresh_domains': ('compras',)},
    'productos': {'attr_name': 'productos', 'refresh_domains': ('productos',)},
    'stock_movimientos': {'attr_name': 'stock_movimientos', 'refresh_domains': ('productos',)},
}


def _snapshot_attr(app, attr_name: str):
    return copy.deepcopy(getattr(app, attr_name))


def _persist_service_rule(app, rule_name: str, *, snapshot: Any = None, payload: Any = None, selected_idx: int | None = None, prov_norm: str | None = None):
    rule = _SERVICE_PERSIST_RULES.get(str(rule_name or '').strip().lower())
    if not rule:
        raise KeyError(f'Regla de persistencia no encontrada: {rule_name}')
    return _persist_and_refresh(
        app,
        rule['attr_name'],
        snapshot=snapshot,
        payload=payload,
        refresh_domains=tuple(rule.get('refresh_domains') or ()),
        selected_idx=selected_idx,
        prov_norm=prov_norm,
    )


def _refresh_listas_selected(app, selected_idx: int | None = None) -> None:
    _refresh_ui_domains(app, 'listas', selected_idx=selected_idx)




def _productos_ensure_root(app) -> dict[str, Any]:
    root = getattr(app, 'productos', None)
    if not isinstance(root, dict):
        root = {}
        app.productos = root
    meta = root.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        root['_meta'] = meta
    meta.setdefault('next_id', 1)
    meta.setdefault('next_codigo', 1)
    items = root.setdefault('items', [])
    if not isinstance(items, list):
        items = []
        root['items'] = items
    rubros = root.setdefault('rubros', [])
    if not isinstance(rubros, list):
        rubros = []
        root['rubros'] = rubros
    unidades = root.setdefault('unidades', ['UNIDAD'])
    if not isinstance(unidades, list) or not unidades:
        unidades = ['UNIDAD']
        root['unidades'] = unidades
    root['rubros'] = [str(x).strip() for x in rubros if str(x).strip()]
    root['unidades'] = [str(x).strip() for x in unidades if str(x).strip()] or ['UNIDAD']
    return root


def _producto_sort_key(item: dict[str, Any]) -> tuple[str, str]:
    return (str(item.get('descripcion', '') or '').strip().casefold(), str(item.get('codigo_interno', '') or '').strip().casefold())


def _producto_norm_codigo(value: Any) -> str:
    txt = str(value or '').strip()
    if not txt:
        return ''
    # normalización suave para códigos importados desde Excel/PDF.
    # Ej.: 123.0 -> 123, sin tocar códigos alfanuméricos reales.
    try:
        f = float(txt.replace(',', '.'))
        if abs(f - int(f)) < 1e-9:
            return str(int(f))
    except Exception:
        pass
    return txt


def _producto_find_by_id(app, producto_id: int | str | None) -> tuple[int, dict[str, Any] | None]:
    root = _productos_ensure_root(app)
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    for idx, item in enumerate(root.get('items', []) or []):
        try:
            if int(item.get('id') or 0) == pid:
                return idx, item
        except Exception:
            continue
    return -1, None


def _producto_codigos_barras_normalizar(value: Any) -> list[str]:
    """Acepta lista o texto separado por coma, punto y coma o saltos de línea."""
    if isinstance(value, str):
        raw_values = value.replace(';', ',').replace('\n', ',').split(',')
    elif isinstance(value, (list, tuple, set)):
        raw_values = list(value)
    elif value is None:
        raw_values = []
    else:
        raw_values = [value]
    salida = []
    vistos = set()
    for raw in raw_values:
        codigo = str(raw or '').strip()
        if not codigo:
            continue
        # No convertir a número: los ceros iniciales forman parte del código.
        clave = codigo.casefold()
        if clave not in vistos:
            vistos.add(clave)
            salida.append(codigo)
    return salida


def _producto_barcode_existe(app, codigo: str, *, ignore_id: int | None = None) -> bool:
    """Compara códigos de barras literalmente; los ceros iniciales son significativos."""
    objetivo = str(codigo or '').strip().casefold()
    if not objetivo:
        return False
    root = _productos_ensure_root(app)
    for item in root.get('items', []) or []:
        try:
            if ignore_id is not None and int(item.get('id') or 0) == int(ignore_id):
                continue
        except Exception:
            pass
        codigos = [item.get('codigo_interno', ''), item.get('codigo', ''), item.get('codigo_barras', '')]
        codigos.extend(_producto_codigos_barras_normalizar(item.get('codigos_barras', item.get('codigos_barra', []))))
        if any(str(raw or '').strip().casefold() == objetivo for raw in codigos):
            return True
    return False


def _producto_codigo_existe(app, codigo: str, *, ignore_id: int | None = None) -> bool:
    codigo_norm = _producto_norm_codigo(codigo).casefold()
    if not codigo_norm:
        return False
    root = _productos_ensure_root(app)
    for item in root.get('items', []) or []:
        try:
            if ignore_id is not None and int(item.get('id') or 0) == int(ignore_id):
                continue
        except Exception:
            pass
        codigos = [
            str(item.get('codigo_interno', '') or '').strip(),
            str(item.get('codigo', '') or '').strip(),
            str(item.get('codigo_barras', '') or '').strip(),
        ]
        codigos.extend(_producto_codigos_barras_normalizar(item.get('codigos_barras', item.get('codigos_barra', []))))
        for raw in codigos:
            if _producto_norm_codigo(raw).casefold() == codigo_norm:
                return True
    return False


def _producto_next_codigo(root: dict[str, Any]) -> str:
    meta = root.setdefault('_meta', {})
    try:
        next_codigo = int(meta.get('next_codigo', 1) or 1)
    except Exception:
        next_codigo = 1
    meta['next_codigo'] = next_codigo + 1
    return f'P{next_codigo:05d}'


def _producto_normalizar_payload(payload: dict[str, Any] | None) -> dict[str, Any]:
    data = dict(payload or {})
    stock_minimo = max(0.0, safe_float(data.get('stock_minimo', data.get('minimo_stock', 0))))
    stock_maximo = max(0.0, safe_float(data.get('stock_maximo', data.get('maximo_stock', 0))))
    dias_sin_movimiento = int(max(0.0, safe_float(data.get('dias_sin_movimiento', data.get('alerta_sin_mov_dias', 90)))))
    return {
        'codigo_interno': str(data.get('codigo_interno', '') or '').strip(),
        'codigo_barras': (_producto_codigos_barras_normalizar(data.get('codigos_barras', data.get('codigo_barras', []))) or [''])[0],
        'codigos_barras': _producto_codigos_barras_normalizar(data.get('codigos_barras', data.get('codigo_barras', []))),
        'descripcion': str(data.get('descripcion', '') or '').strip(),
        'rubro': str(data.get('rubro', '') or '').strip(),
        'unidad': str(data.get('unidad', '') or '').strip() or 'UNIDAD',
        'activo': bool(data.get('activo', True)),
        'obs': str(data.get('obs', '') or '').strip(),
        'costo_compra': safe_float(data.get('costo_compra', data.get('costo_ultima_compra', 0))),
        'costo_promedio': safe_float(data.get('costo_promedio', 0)),
        'costo_reposicion': safe_float(data.get('costo_reposicion', 0)),
        'costo_manual': safe_float(data.get('costo_manual', 0)),
        'usar_costo_manual': bool(data.get('usar_costo_manual', False)),
        'stock_minimo': stock_minimo,
        'stock_maximo': stock_maximo,
        'dias_sin_movimiento': dias_sin_movimiento or 90,
    }


def _producto_ensure_desde_compra_item(app, item: dict[str, Any] | None) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    row = item if isinstance(item, dict) else {}
    codigo = _producto_norm_codigo(row.get('codigo', '') or '')
    descripcion = str(row.get('descripcion', '') or row.get('desc', '') or '').strip()
    existente = _producto_buscar_para_stock(app, codigo=codigo, descripcion=descripcion)
    if existente is not None:
        actualizado = False
        codigo_existente = _producto_norm_codigo(existente.get('codigo_interno', '') or existente.get('codigo', '') or '')
        if codigo and not codigo_existente and not _producto_codigo_existe(app, codigo):
            existente['codigo_interno'] = codigo
            if not _producto_norm_codigo(existente.get('codigo', '') or ''):
                existente['codigo'] = codigo
            existente['actualizado'] = _dt.datetime.now().isoformat(timespec='seconds')
            actualizado = True
        try:
            row['producto_id'] = int(existente.get('id') or 0)
        except Exception:
            pass
        return {'created': False, 'updated': actualizado, 'producto': existente}
    if not codigo:
        return {'created': False, 'producto': None}

    meta = root.setdefault('_meta', {})
    try:
        next_id = int(meta.get('next_id', 1) or 1)
    except Exception:
        next_id = 1
    meta['next_id'] = next_id + 1
    now = _dt.datetime.now().isoformat(timespec='seconds')
    nuevo = {
        'id': next_id,
        'codigo_interno': _producto_norm_codigo(codigo),
        'codigo': _producto_norm_codigo(codigo),
        'descripcion': descripcion or codigo,
        'rubro': '',
        'unidad': 'UNIDAD',
        'activo': True,
        'obs': 'Auto creado desde compras',
        'costo_compra': 0.0,
        'costo_promedio': 0.0,
        'costo_reposicion': 0.0,
        'costo_manual': 0.0,
        'usar_costo_manual': False,
        'creado': now,
        'actualizado': now,
    }
    root.setdefault('items', []).append(nuevo)
    root['items'] = sorted(root.get('items', []), key=_producto_sort_key)
    unidades = sorted({str(x).strip() for x in (root.get('unidades') or ['UNIDAD']) if str(x).strip()}) or ['UNIDAD']
    if 'UNIDAD' not in unidades:
        unidades.append('UNIDAD')
    root['unidades'] = sorted(set(unidades))
    try:
        row['producto_id'] = int(nuevo.get('id') or 0)
    except Exception:
        pass
    return {'created': True, 'producto': nuevo}



def producto_precio_lista_info(app, producto: dict[str, Any] | None = None, *, codigo: str = '', descripcion: str = '') -> dict[str, Any]:
    data = producto if isinstance(producto, dict) else {}
    codigo_busq = {
        _producto_norm_codigo(data.get('codigo_interno', '') or '').casefold(),
        _producto_norm_codigo(data.get('codigo', '') or '').casefold(),
        _producto_norm_codigo(data.get('codigo_barras', '') or '').casefold(),
        _producto_norm_codigo(codigo).casefold(),
    }
    codigo_busq.discard('')
    desc_busq = str(descripcion or data.get('descripcion', '') or '').strip().casefold()
    listas = list(getattr(app, 'listas', []) or [])
    cotizacion = safe_float(getattr(app, '_dolar_bna_venta', 0) or 0)
    for lst in listas:
        rows = list((lst or {}).get('rows', []) or [])
        selected_key = str((lst or {}).get('selected_key', '') or '').strip()
        moneda = str((lst or {}).get('moneda', 'AR$') or 'AR$').strip()
        if moneda not in ('AR$', 'U$D'):
            sk = selected_key.upper()
            moneda = 'U$D' if (sk in ('USD', 'U$D') or 'USD' in sk) else 'AR$'
        for row in rows:
            if not isinstance(row, dict):
                continue
            codigo_row = _producto_norm_codigo(row.get('codigo', '') or '').casefold()
            desc_row = str(row.get('descripcion', '') or '').strip().casefold()
            if codigo_busq:
                if codigo_row not in codigo_busq:
                    continue
            elif desc_busq and desc_row != desc_busq:
                continue
            prices = row.get('prices', {}) or {}
            valor_base = 0.0
            clave_usada = selected_key
            if selected_key:
                valor = safe_float(prices.get(selected_key, 0))
                if valor > 0:
                    valor_base = valor
            if valor_base <= 0:
                for k, raw in prices.items():
                    valor = safe_float(raw)
                    if valor > 0:
                        valor_base = valor
                        clave_usada = str(k or '').strip()
                        break
            if valor_base <= 0:
                continue
            valor_pesos = valor_base
            convertido = False
            if moneda == 'U$D' and cotizacion > 0:
                valor_pesos = valor_base * cotizacion
                convertido = True
            return {
                'ok': True,
                'lista_nombre': str((lst or {}).get('nombre', '') or '').strip(),
                'selected_key': clave_usada,
                'moneda': moneda,
                'precio_base': valor_base,
                'precio_pesos': valor_pesos,
                'cotizacion': cotizacion,
                'convertido_a_pesos': convertido,
                'codigo': str(row.get('codigo', '') or '').strip(),
                'descripcion': str(row.get('descripcion', '') or '').strip(),
            }
    return {
        'ok': False,
        'lista_nombre': '',
        'selected_key': '',
        'moneda': 'AR$',
        'precio_base': 0.0,
        'precio_pesos': 0.0,
        'cotizacion': cotizacion,
        'convertido_a_pesos': False,
        'codigo': '',
        'descripcion': '',
    }


def _producto_precio_base_desde_listas(app, producto: dict[str, Any] | None = None, *, codigo: str = '', descripcion: str = '') -> float:
    info = producto_precio_lista_info(app, producto, codigo=codigo, descripcion=descripcion)
    return safe_float(info.get('precio_pesos', 0))


def producto_costo_fuente(app, producto: dict[str, Any] | None, *, prefer_manual: bool = True) -> str:
    data = producto or {}
    manual = safe_float(data.get('costo_manual', 0))
    if prefer_manual and bool(data.get('usar_costo_manual', False)) and manual > 0:
        return 'MANUAL'
    if safe_float(data.get('costo_promedio', 0)) > 0:
        return 'PROMEDIO'
    if safe_float(data.get('costo_reposicion', 0)) > 0:
        return 'REPOSICION'
    if safe_float(data.get('costo_compra', data.get('costo_ultima_compra', 0))) > 0:
        return 'COMPRA'
    if manual > 0:
        return 'MANUAL'
    if app is not None and _producto_precio_base_desde_listas(app, data) > 0:
        return 'LISTA_BASE'
    return ''


def producto_costo_unitario(app, producto: dict[str, Any] | None, *, prefer_manual: bool = True) -> float:
    data = producto or {}
    manual = safe_float(data.get('costo_manual', 0))
    if prefer_manual and bool(data.get('usar_costo_manual', False)) and manual > 0:
        return manual
    for key in ('costo_promedio', 'costo_reposicion', 'costo_compra'):
        val = safe_float(data.get(key, 0))
        if val > 0:
            return val
    if manual > 0:
        return manual
    if app is not None:
        return _producto_precio_base_desde_listas(app, data)
    return 0.0


def _producto_precio_estimado_desde_listas(app, producto: dict[str, Any] | None) -> float:
    if not isinstance(producto, dict):
        return 0.0
    return _producto_precio_base_desde_listas(app, producto)


def producto_valorizacion(app, producto: dict[str, Any] | None) -> dict[str, Any]:
    if not isinstance(producto, dict):
        return {
            'stock_actual': 0.0,
            'costo_unitario': 0.0,
            'costo_fuente': '',
            'valor_stock': 0.0,
            'precio_estimado': 0.0,
            'margen_unitario_estimado': 0.0,
            'margen_stock_estimado': 0.0,
        }
    try:
        pid = int(producto.get('id') or 0)
    except Exception:
        pid = 0
    stock_actual = stock_get_actual(app, pid) if pid > 0 else 0.0
    costo_unitario = producto_costo_unitario(app, producto, prefer_manual=True)
    precio_estimado = _producto_precio_estimado_desde_listas(app, producto)
    margen_unit = precio_estimado - costo_unitario if precio_estimado > 0 else 0.0
    precio_info = producto_precio_lista_info(app, producto)
    return {
        'stock_actual': stock_actual,
        'costo_unitario': costo_unitario,
        'costo_fuente': producto_costo_fuente(app, producto, prefer_manual=True),
        'valor_stock': stock_actual * costo_unitario,
        'precio_estimado': precio_estimado,
        'precio_lista_base': safe_float(precio_info.get('precio_base', 0)),
        'precio_lista_pesos': safe_float(precio_info.get('precio_pesos', 0)),
        'precio_lista_moneda': str(precio_info.get('moneda', 'AR$') or 'AR$'),
        'precio_lista_convertido': bool(precio_info.get('convertido_a_pesos', False)),
        'margen_unitario_estimado': margen_unit,
        'margen_stock_estimado': margen_unit * stock_actual,
    }


def productos_resumen_valorizacion(app) -> dict[str, Any]:
    _productos_ensure_root(app)
    rows = []
    total_stock = 0.0
    total_inmovilizado = 0.0
    total_margen_estimado_stock = 0.0
    for item in sorted(getattr(app, 'productos', {}).get('items', []) or [], key=_producto_sort_key):
        info = producto_valorizacion(app, item)
        row = {
            'producto_id': int(item.get('id') or 0),
            'codigo_interno': str(item.get('codigo_interno', '') or '').strip(),
            'descripcion': str(item.get('descripcion', '') or '').strip(),
            'rubro': str(item.get('rubro', '') or '').strip(),
            'unidad': str(item.get('unidad', '') or '').strip() or 'UNIDAD',
            'activo': bool(item.get('activo', True)),
            'costo_compra': safe_float(item.get('costo_compra', 0)),
            'costo_promedio': safe_float(item.get('costo_promedio', 0)),
            'costo_reposicion': safe_float(item.get('costo_reposicion', 0)),
            'costo_manual': safe_float(item.get('costo_manual', 0)),
            'usar_costo_manual': bool(item.get('usar_costo_manual', False)),
            **info,
        }
        total_stock += safe_float(row.get('stock_actual', 0))
        total_inmovilizado += safe_float(row.get('valor_stock', 0))
        total_margen_estimado_stock += safe_float(row.get('margen_stock_estimado', 0))
        rows.append(row)
    return {
        'rows': rows,
        'total_stock': total_stock,
        'total_inmovilizado': total_inmovilizado,
        'total_margen_estimado_stock': total_margen_estimado_stock,
    }


def _stock_producto_map(app) -> dict[int, dict[str, Any]]:
    root = _productos_ensure_root(app)
    out: dict[int, dict[str, Any]] = {}
    for item in root.get('items', []) or []:
        try:
            pid = int(item.get('id') or 0)
        except Exception:
            pid = 0
        if pid > 0:
            out[pid] = item
    return out


def _stock_fecha_en_rango(fecha_txt: str, desde_dt: _dt.date | None, hasta_dt: _dt.date | None) -> tuple[bool, _dt.date | None]:
    fecha_dt = parse_fecha_ddmmyyyy(str(fecha_txt or '').strip())
    if fecha_dt is None:
        return False, None
    if desde_dt is not None and fecha_dt < desde_dt:
        return False, fecha_dt
    if hasta_dt is not None and fecha_dt > hasta_dt:
        return False, fecha_dt
    return True, fecha_dt


def stock_reporte_movimientos(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    producto_id: int | None = None,
    tipo: str = '',
    origen_tipo: str = '',
) -> dict[str, Any]:
    prod_map = _stock_producto_map(app)
    tipo_norm = str(tipo or '').strip().upper()
    origen_norm = str(origen_tipo or '').strip().upper()
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None

    rows = []
    total_entradas = 0.0
    total_salidas = 0.0
    total_ajustes = 0.0
    for mov in sorted(_stock_ensure_root(app).get('movs', []) or [], key=_stock_sort_key, reverse=True):
        mov_pid = int(mov.get('producto_id') or 0)
        if pid > 0 and mov_pid != pid:
            continue
        mov_tipo = str(mov.get('tipo', '') or '').strip().upper()
        if tipo_norm and mov_tipo != tipo_norm:
            continue
        mov_origen = str(mov.get('origen_tipo', '') or '').strip().upper()
        if origen_norm and mov_origen != origen_norm:
            continue
        ok_fecha, fecha_dt = _stock_fecha_en_rango(mov.get('fecha', ''), desde_dt, hasta_dt)
        if not ok_fecha:
            continue
        producto = prod_map.get(mov_pid) or {}
        cantidad = safe_float(mov.get('cantidad', 0))
        if mov_tipo == 'AJUSTE':
            total_ajustes += cantidad
        elif cantidad >= 0:
            total_entradas += cantidad
        else:
            total_salidas += abs(cantidad)
        rows.append({
            'movimiento_id': int(mov.get('id') or 0),
            'fecha': str(mov.get('fecha', '') or ''),
            'fecha_dt': fecha_dt,
            'producto_id': mov_pid,
            'codigo_interno': str(producto.get('codigo_interno', '') or ''),
            'descripcion': str(producto.get('descripcion', '') or mov.get('obs', '') or ''),
            'rubro': str(producto.get('rubro', '') or ''),
            'tipo': mov_tipo,
            'cantidad': cantidad,
            'stock_previo': safe_float(mov.get('stock_previo', 0)),
            'stock_final': safe_float(mov.get('stock_final', 0)),
            'motivo': str(mov.get('motivo', '') or ''),
            'obs': str(mov.get('obs', '') or ''),
            'origen_tipo': mov_origen,
            'origen_id': str(mov.get('origen_id', '') or ''),
            'auto': bool(mov.get('auto', False)),
        })
    return {
        'rows': rows,
        'cantidad_movimientos': len(rows),
        'total_entradas': total_entradas,
        'total_salidas': total_salidas,
        'total_ajustes': total_ajustes,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
    }


def stock_reporte_diferencias(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    producto_id: int | None = None,
) -> dict[str, Any]:
    base = stock_reporte_movimientos(app, fecha_desde=fecha_desde, fecha_hasta=fecha_hasta, producto_id=producto_id, tipo='AJUSTE')
    rows = []
    aumentos = 0.0
    disminuciones = 0.0
    diferencias_abs = 0.0
    for mov in base.get('rows') or []:
        diferencia = safe_float(mov.get('stock_final', 0)) - safe_float(mov.get('stock_previo', 0))
        diferencias_abs += abs(diferencia)
        if diferencia >= 0:
            aumentos += diferencia
            direccion = 'AUMENTO'
        else:
            disminuciones += abs(diferencia)
            direccion = 'DISMINUCIÓN'
        rows.append({
            **mov,
            'stock_teorico': safe_float(mov.get('stock_previo', 0)),
            'stock_ajustado': safe_float(mov.get('stock_final', 0)),
            'diferencia': diferencia,
            'direccion': direccion,
        })
    return {
        'rows': rows,
        'cantidad_diferencias': len(rows),
        'total_aumentos': aumentos,
        'total_disminuciones': disminuciones,
        'total_diferencias_abs': diferencias_abs,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
    }


def stock_reporte_costo_periodo(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    producto_id: int | None = None,
) -> dict[str, Any]:
    _productos_ensure_root(app)
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    try:
        pid_filter = int(producto_id or 0)
    except Exception:
        pid_filter = 0

    ag: dict[tuple[int, str, str], dict[str, Any]] = {}
    compras_count = 0
    qty_total = 0.0
    costo_base_total = 0.0
    iva_total = 0.0
    costo_total = 0.0
    for item in list((getattr(app, 'compras', {}) or {}).get('items', []) or []):
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        ok_fecha, fecha_dt = _stock_fecha_en_rango(item.get('fecha', ''), desde_dt, hasta_dt)
        if not ok_fecha:
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('descripcion', ''),
        ) or {}
        try:
            pid = int(producto.get('id') or item.get('producto_id') or 0)
        except Exception:
            pid = 0
        if pid_filter > 0 and pid != pid_filter:
            continue
        codigo = str(producto.get('codigo_interno', '') or item.get('codigo', '') or '').strip()
        descripcion = str(producto.get('descripcion', '') or item.get('descripcion', '') or '').strip()
        clave = (pid, codigo, descripcion)
        qty = safe_float(item.get('cantidad', 0))
        costo_u = safe_float(item.get('costo_unitario', 0))
        base = safe_float(item.get('costo_total', qty * costo_u))
        iva = safe_float(item.get('iva_monto_compra', 0))
        total = safe_float(item.get('prov_monto', base + iva))
        rubro = str(producto.get('rubro', '') or '')
        g = ag.setdefault(clave, {
            'producto_id': pid,
            'codigo_interno': codigo,
            'descripcion': descripcion,
            'rubro': rubro,
            'cantidad': 0.0,
            'costo_unitario_promedio': 0.0,
            'costo_base': 0.0,
            'iva': 0.0,
            'costo_total': 0.0,
            'compras': 0,
            'ultima_fecha': '',
            'ultima_fecha_dt': None,
        })
        g['cantidad'] += qty
        g['costo_base'] += base
        g['iva'] += iva
        g['costo_total'] += total
        g['compras'] += 1
        if g['cantidad'] > 0:
            g['costo_unitario_promedio'] = g['costo_base'] / g['cantidad']
        if g.get('ultima_fecha_dt') is None or (fecha_dt is not None and fecha_dt >= g.get('ultima_fecha_dt')):
            g['ultima_fecha_dt'] = fecha_dt
            g['ultima_fecha'] = str(item.get('fecha', '') or '')
        compras_count += 1
        qty_total += qty
        costo_base_total += base
        iva_total += iva
        costo_total += total
    rows = sorted(ag.values(), key=lambda x: (-safe_float(x.get('costo_total', 0)), str(x.get('descripcion', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_compras': compras_count,
        'cantidad_productos': len(rows),
        'cantidad_total': qty_total,
        'costo_base_total': costo_base_total,
        'iva_total': iva_total,
        'costo_total': costo_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
    }




def _stock_periodo_days(fecha_desde: str = '', fecha_hasta: str = '', rows: list[dict[str, Any]] | None = None) -> int:
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    if desde_dt is None or hasta_dt is None:
        fechas = []
        for row in list(rows or []):
            fecha_dt = row.get('fecha_dt') if isinstance(row, dict) else None
            if isinstance(fecha_dt, _dt.date):
                fechas.append(fecha_dt)
                continue
            fecha_txt = row.get('fecha', '') if isinstance(row, dict) else ''
            fecha_dt = parse_fecha_ddmmyyyy(str(fecha_txt or '').strip()) if str(fecha_txt or '').strip() else None
            if isinstance(fecha_dt, _dt.date):
                fechas.append(fecha_dt)
        if fechas:
            desde_dt = min(fechas) if desde_dt is None else desde_dt
            hasta_dt = max(fechas) if hasta_dt is None else hasta_dt
    if desde_dt is not None and hasta_dt is not None:
        dias = (hasta_dt - desde_dt).days + 1
        return max(1, dias)
    return 30


def stock_costos_gerenciales_producto(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    rubro: str = '',
    incluir_inactivos: bool = False,
    estado: str = '',
) -> dict[str, Any]:
    valorizacion = productos_resumen_valorizacion(app)
    alertas = productos_alertas_stock(app)
    movimientos = stock_reporte_movimientos(app, fecha_desde=fecha_desde, fecha_hasta=fecha_hasta)
    dias_periodo = _stock_periodo_days(fecha_desde, fecha_hasta, movimientos.get('rows') or [])
    rubro_sel = str(rubro or '').strip().casefold()
    alertas_map = {int(r.get('producto_id') or 0): r for r in (alertas.get('rows') or [])}
    mov_map: dict[int, dict[str, Any]] = {}
    ventas_unidades = 0.0
    compras_unidades = 0.0
    for mov in list(movimientos.get('rows') or []):
        pid = int(mov.get('producto_id') or 0)
        if pid <= 0:
            continue
        row = mov_map.setdefault(pid, {
            'entradas': 0.0,
            'salidas': 0.0,
            'ajuste_neto': 0.0,
            'ventas_unidades': 0.0,
            'compras_unidades': 0.0,
            'cantidad_movimientos': 0,
            'ultima_fecha': '',
            'ultima_fecha_dt': None,
        })
        row['cantidad_movimientos'] += 1
        mov_tipo = str(mov.get('tipo', '') or '').strip().upper()
        qty = safe_float(mov.get('cantidad', 0))
        origen = str(mov.get('origen_tipo', '') or '').strip().upper()
        if mov_tipo == 'ENTRADA':
            row['entradas'] += abs(qty)
            if origen == 'COMPRA':
                row['compras_unidades'] += abs(qty)
                compras_unidades += abs(qty)
        elif mov_tipo == 'SALIDA':
            row['salidas'] += abs(qty)
            if origen == 'FACTURA':
                row['ventas_unidades'] += abs(qty)
                ventas_unidades += abs(qty)
        elif mov_tipo == 'AJUSTE':
            row['ajuste_neto'] += qty
        fecha_dt = mov.get('fecha_dt')
        if row.get('ultima_fecha_dt') is None or (isinstance(fecha_dt, _dt.date) and fecha_dt >= row.get('ultima_fecha_dt')):
            row['ultima_fecha_dt'] = fecha_dt
            row['ultima_fecha'] = str(mov.get('fecha', '') or '')

    rows = []
    total_stock = 0.0
    total_valor_stock = 0.0
    total_margen_stock = 0.0
    total_ventas = 0.0
    total_compras = 0.0
    total_entradas = 0.0
    total_salidas = 0.0
    total_ajustes = 0.0
    for base in list(valorizacion.get('rows') or []):
        pid = int(base.get('producto_id') or 0)
        activo = bool(base.get('activo', True))
        if not incluir_inactivos and not activo:
            continue
        rubro_txt = str(base.get('rubro', '') or '').strip()
        rubro_cmp = rubro_txt.casefold() if rubro_txt else '(sin rubro)'
        if rubro_sel and rubro_sel != 'todos' and rubro_cmp != rubro_sel:
            continue
        mov = mov_map.get(pid) or {}
        alerta = alertas_map.get(pid) or {}
        stock_actual = safe_float(base.get('stock_actual', 0))
        entradas = safe_float(mov.get('entradas', 0))
        salidas = safe_float(mov.get('salidas', 0))
        ajuste_neto = safe_float(mov.get('ajuste_neto', 0))
        stock_inicio = max(0.0, stock_actual - entradas + salidas - ajuste_neto)
        stock_promedio = (stock_inicio + stock_actual) / 2.0
        ventas_qty = safe_float(mov.get('ventas_unidades', 0))
        compras_qty = safe_float(mov.get('compras_unidades', 0))
        rotacion = (ventas_qty / stock_promedio) if stock_promedio > 0 else 0.0
        cobertura_dias = (stock_actual / (ventas_qty / float(dias_periodo))) if ventas_qty > 0 and dias_periodo > 0 else 0.0
        margen_unitario = safe_float(base.get('precio_estimado', 0)) - safe_float(base.get('costo_unitario', 0))
        row = {
            'producto_id': pid,
            'codigo_interno': str(base.get('codigo_interno', '') or ''),
            'descripcion': str(base.get('descripcion', '') or ''),
            'rubro': rubro_txt,
            'activo': activo,
            'stock_actual': stock_actual,
            'stock_inicio_aprox': stock_inicio,
            'stock_promedio_aprox': stock_promedio,
            'entradas_periodo': entradas,
            'salidas_periodo': salidas,
            'ajuste_neto_periodo': ajuste_neto,
            'ventas_unidades_periodo': ventas_qty,
            'compras_unidades_periodo': compras_qty,
            'cantidad_movimientos_periodo': int(mov.get('cantidad_movimientos', 0) or 0),
            'ultima_fecha_mov': str(alerta.get('ultima_fecha_mov', mov.get('ultima_fecha', '')) or mov.get('ultima_fecha', '')),
            'dias_sin_movimiento': int(alerta.get('dias_sin_movimiento', 0) or 0),
            'stock_minimo': safe_float(alerta.get('stock_minimo', 0)),
            'stock_maximo': safe_float(alerta.get('stock_maximo', 0)),
            'alertas': list(alerta.get('alertas') or []),
            'costo_fuente': str(base.get('costo_fuente', '') or ''),
            'costo_unitario': safe_float(base.get('costo_unitario', 0)),
            'precio_estimado': safe_float(base.get('precio_estimado', 0)),
            'valor_stock': safe_float(base.get('valor_stock', 0)),
            'margen_unitario_estimado': margen_unitario,
            'margen_stock_estimado': safe_float(base.get('margen_stock_estimado', 0)),
            'rotacion_aprox': rotacion,
            'cobertura_dias_aprox': cobertura_dias,
        }
        rows.append(row)
        total_stock += stock_actual
        total_valor_stock += safe_float(row.get('valor_stock', 0))
        total_margen_stock += safe_float(row.get('margen_stock_estimado', 0))
        total_ventas += ventas_qty
        total_compras += compras_qty
        total_entradas += entradas
        total_salidas += salidas
        total_ajustes += ajuste_neto
    rows = sorted(rows, key=lambda x: (-safe_float(x.get('valor_stock', 0)), str(x.get('descripcion', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_productos': len(rows),
        'dias_periodo': dias_periodo,
        'stock_total': total_stock,
        'valor_stock_total': total_valor_stock,
        'margen_stock_total': total_margen_stock,
        'ventas_unidades_total': total_ventas,
        'compras_unidades_total': total_compras,
        'entradas_total': total_entradas,
        'salidas_total': total_salidas,
        'ajuste_neto_total': total_ajustes,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'rubro': str(rubro or ''),
        'incluir_inactivos': bool(incluir_inactivos),
    }


def stock_costos_gerenciales_rubro(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    rubro: str = '',
    incluir_inactivos: bool = False,
    estado: str = '',
) -> dict[str, Any]:
    base = stock_costos_gerenciales_producto(
        app,
        fecha_desde=fecha_desde,
        fecha_hasta=fecha_hasta,
        rubro=rubro,
        incluir_inactivos=incluir_inactivos,
        estado=estado,
    )
    ag: dict[str, dict[str, Any]] = {}
    for row in list(base.get('rows') or []):
        rubro_txt = str(row.get('rubro', '') or '').strip() or '(Sin rubro)'
        g = ag.setdefault(rubro_txt, {
            'rubro': rubro_txt,
            'productos': 0,
            'stock_actual': 0.0,
            'valor_stock': 0.0,
            'margen_stock_estimado': 0.0,
            'entradas_periodo': 0.0,
            'salidas_periodo': 0.0,
            'ventas_unidades_periodo': 0.0,
            'compras_unidades_periodo': 0.0,
            'ajuste_neto_periodo': 0.0,
            'cantidad_movimientos_periodo': 0,
            'productos_con_alerta': 0,
            'dias_sin_movimiento_max': 0,
            'stock_promedio_aprox': 0.0,
        })
        g['productos'] += 1
        g['stock_actual'] += safe_float(row.get('stock_actual', 0))
        g['valor_stock'] += safe_float(row.get('valor_stock', 0))
        g['margen_stock_estimado'] += safe_float(row.get('margen_stock_estimado', 0))
        g['entradas_periodo'] += safe_float(row.get('entradas_periodo', 0))
        g['salidas_periodo'] += safe_float(row.get('salidas_periodo', 0))
        g['ventas_unidades_periodo'] += safe_float(row.get('ventas_unidades_periodo', 0))
        g['compras_unidades_periodo'] += safe_float(row.get('compras_unidades_periodo', 0))
        g['ajuste_neto_periodo'] += safe_float(row.get('ajuste_neto_periodo', 0))
        g['cantidad_movimientos_periodo'] += int(row.get('cantidad_movimientos_periodo', 0) or 0)
        g['stock_promedio_aprox'] += safe_float(row.get('stock_promedio_aprox', 0))
        g['dias_sin_movimiento_max'] = max(int(g.get('dias_sin_movimiento_max', 0) or 0), int(row.get('dias_sin_movimiento', 0) or 0))
        if row.get('alertas'):
            g['productos_con_alerta'] += 1
    rows = []
    for rubro_txt, g in ag.items():
        stock_promedio = safe_float(g.get('stock_promedio_aprox', 0))
        ventas_qty = safe_float(g.get('ventas_unidades_periodo', 0))
        dias_periodo = int(base.get('dias_periodo', 30) or 30)
        g['rotacion_aprox'] = (ventas_qty / stock_promedio) if stock_promedio > 0 else 0.0
        g['cobertura_dias_aprox'] = (safe_float(g.get('stock_actual', 0)) / (ventas_qty / float(dias_periodo))) if ventas_qty > 0 and dias_periodo > 0 else 0.0
        rows.append(g)
    rows.sort(key=lambda x: (-safe_float(x.get('valor_stock', 0)), str(x.get('rubro', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_rubros': len(rows),
        'dias_periodo': int(base.get('dias_periodo', 30) or 30),
        'stock_total': safe_float(base.get('stock_total', 0)),
        'valor_stock_total': safe_float(base.get('valor_stock_total', 0)),
        'margen_stock_total': safe_float(base.get('margen_stock_total', 0)),
        'ventas_unidades_total': safe_float(base.get('ventas_unidades_total', 0)),
        'compras_unidades_total': safe_float(base.get('compras_unidades_total', 0)),
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'rubro': str(rubro or ''),
    }


def stock_costos_variacion(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    rubro: str = '',
    incluir_inactivos: bool = False,
    estado: str = '',
) -> dict[str, Any]:
    valorizacion = productos_resumen_valorizacion(app)
    costos_periodo = stock_reporte_costo_periodo(app, fecha_desde=fecha_desde, fecha_hasta=fecha_hasta)
    costo_map = {int(r.get('producto_id') or 0): r for r in (costos_periodo.get('rows') or [])}
    rubro_sel = str(rubro or '').strip().casefold()
    rows = []
    sin_base = 0
    con_suba_repo = 0
    con_baja_repo = 0
    for base in list(valorizacion.get('rows') or []):
        pid = int(base.get('producto_id') or 0)
        activo = bool(base.get('activo', True))
        if not incluir_inactivos and not activo:
            continue
        rubro_txt = str(base.get('rubro', '') or '').strip()
        rubro_cmp = rubro_txt.casefold() if rubro_txt else '(sin rubro)'
        if rubro_sel and rubro_sel != 'todos' and rubro_cmp != rubro_sel:
            continue
        periodo = costo_map.get(pid) or {}
        costo_periodo_promedio = safe_float(periodo.get('costo_unitario_promedio', 0))
        costo_promedio_actual = safe_float(base.get('costo_promedio', 0))
        costo_reposicion_actual = safe_float(base.get('costo_reposicion', 0))
        costo_compra_actual = safe_float(base.get('costo_compra', 0))
        costo_unitario_actual = safe_float(base.get('costo_unitario', 0))
        precio = safe_float(base.get('precio_estimado', 0))
        var_promedio_pct = ((costo_promedio_actual - costo_periodo_promedio) / costo_periodo_promedio * 100.0) if costo_periodo_promedio > 0 else 0.0
        var_repo_pct = ((costo_reposicion_actual - costo_periodo_promedio) / costo_periodo_promedio * 100.0) if costo_periodo_promedio > 0 else 0.0
        margen_pct = ((precio - costo_unitario_actual) / precio * 100.0) if precio > 0 else 0.0
        if costo_periodo_promedio <= 0:
            sin_base += 1
        elif var_repo_pct > 0.01:
            con_suba_repo += 1
        elif var_repo_pct < -0.01:
            con_baja_repo += 1
        rows.append({
            'producto_id': pid,
            'codigo_interno': str(base.get('codigo_interno', '') or ''),
            'descripcion': str(base.get('descripcion', '') or ''),
            'rubro': rubro_txt,
            'activo': activo,
            'compras_periodo': int(periodo.get('compras', 0) or 0),
            'cantidad_periodo': safe_float(periodo.get('cantidad', 0)),
            'ultima_fecha': str(periodo.get('ultima_fecha', '') or ''),
            'costo_periodo_promedio': costo_periodo_promedio,
            'costo_compra_actual': costo_compra_actual,
            'costo_promedio_actual': costo_promedio_actual,
            'costo_reposicion_actual': costo_reposicion_actual,
            'costo_unitario_actual': costo_unitario_actual,
            'precio_estimado': precio,
            'variacion_promedio_pct': var_promedio_pct,
            'variacion_reposicion_pct': var_repo_pct,
            'margen_pct_precio': margen_pct,
            'valor_stock': safe_float(base.get('valor_stock', 0)),
            'stock_actual': safe_float(base.get('stock_actual', 0)),
            'costo_fuente': str(base.get('costo_fuente', '') or ''),
        })
    rows.sort(key=lambda x: (-abs(safe_float(x.get('variacion_reposicion_pct', 0))), -safe_float(x.get('valor_stock', 0)), str(x.get('descripcion', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_productos': len(rows),
        'sin_base_periodo': sin_base,
        'con_suba_reposicion': con_suba_repo,
        'con_baja_reposicion': con_baja_repo,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'rubro': str(rubro or ''),
    }


def stock_costos_resumen_ejecutivo(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    rubro: str = '',
    incluir_inactivos: bool = False,
    estado: str = '',
) -> dict[str, Any]:
    base = stock_costos_gerenciales_producto(
        app,
        fecha_desde=fecha_desde,
        fecha_hasta=fecha_hasta,
        rubro=rubro,
        incluir_inactivos=incluir_inactivos,
        estado=estado,
    )
    alertas = productos_alertas_stock(app)
    alertas_rows = list(alertas.get('rows') or [])
    rubro_sel = str(rubro or '').strip().casefold()
    if rubro_sel and rubro_sel != 'todos':
        filtered = []
        for row in alertas_rows:
            rubro_txt = str(row.get('rubro', '') or '').strip()
            rubro_cmp = rubro_txt.casefold() if rubro_txt else '(sin rubro)'
            if rubro_cmp == rubro_sel:
                filtered.append(row)
        alertas_rows = filtered
    faltantes = 0
    bajo_minimo = 0
    sobrestock = 0
    sin_mov = 0
    for row in alertas_rows:
        estados = {str(x).strip().upper() for x in list(row.get('alertas') or [])}
        if 'FALTANTE' in estados:
            faltantes += 1
        if 'BAJO MÍNIMO' in estados or 'BAJO MINIMO' in estados:
            bajo_minimo += 1
        if 'SOBRESTOCK' in estados:
            sobrestock += 1
        if 'SIN MOVIMIENTO' in estados:
            sin_mov += 1
    productos = list(base.get('rows') or [])
    margen_negativo = sum(1 for r in productos if safe_float(r.get('margen_unitario_estimado', 0)) < 0)
    sin_costo = sum(1 for r in productos if safe_float(r.get('costo_unitario', 0)) <= 0)
    sin_precio = sum(1 for r in productos if safe_float(r.get('precio_estimado', 0)) <= 0)
    con_ventas = sum(1 for r in productos if safe_float(r.get('ventas_unidades_periodo', 0)) > 0)
    stock_promedio_total = sum(safe_float(r.get('stock_promedio_aprox', 0)) for r in productos)
    ventas_unidades = safe_float(base.get('ventas_unidades_total', 0))
    dias_periodo = int(base.get('dias_periodo', 30) or 30)
    rotacion_total = (ventas_unidades / stock_promedio_total) if stock_promedio_total > 0 else 0.0
    cobertura_total = (safe_float(base.get('stock_total', 0)) / (ventas_unidades / float(dias_periodo))) if ventas_unidades > 0 and dias_periodo > 0 else 0.0
    rows = [
        {'indicador': 'Productos analizados', 'valor': len(productos), 'detalle': 'Activos' if not incluir_inactivos else 'Activos + inactivos'},
        {'indicador': 'Stock total actual', 'valor': safe_float(base.get('stock_total', 0)), 'detalle': 'Unidades actuales'},
        {'indicador': 'Stock valorizado', 'valor': safe_float(base.get('valor_stock_total', 0)), 'detalle': 'Costo actual aplicado'},
        {'indicador': 'Margen estimado sobre stock', 'valor': safe_float(base.get('margen_stock_total', 0)), 'detalle': 'Precio estimado menos costo'},
        {'indicador': 'Compras del período', 'valor': safe_float(base.get('compras_unidades_total', 0)), 'detalle': 'Unidades ingresadas por compra'},
        {'indicador': 'Ventas del período', 'valor': ventas_unidades, 'detalle': 'Unidades salidas por factura'},
        {'indicador': 'Rotación aproximada', 'valor': rotacion_total, 'detalle': 'Ventas / stock promedio aprox.'},
        {'indicador': 'Cobertura aproximada', 'valor': cobertura_total, 'detalle': 'Días al ritmo del período'},
        {'indicador': 'Productos con ventas', 'valor': con_ventas, 'detalle': 'Con salida por factura en el rango'},
        {'indicador': 'Productos faltantes', 'valor': faltantes, 'detalle': 'Stock actual <= 0'},
        {'indicador': 'Productos bajo mínimo', 'valor': bajo_minimo, 'detalle': 'Con alerta de mínimo'},
        {'indicador': 'Productos con sobrestock', 'valor': sobrestock, 'detalle': 'Con alerta de máximo'},
        {'indicador': 'Productos sin movimiento', 'valor': sin_mov, 'detalle': 'Según alerta configurada'},
        {'indicador': 'Productos sin costo', 'valor': sin_costo, 'detalle': 'Costo unitario actual <= 0'},
        {'indicador': 'Productos sin precio', 'valor': sin_precio, 'detalle': 'Precio estimado <= 0'},
        {'indicador': 'Productos con margen negativo', 'valor': margen_negativo, 'detalle': 'Precio estimado menor al costo'},
    ]
    return {
        'rows': rows,
        'dias_periodo': dias_periodo,
        'stock_total': safe_float(base.get('stock_total', 0)),
        'valor_stock_total': safe_float(base.get('valor_stock_total', 0)),
        'margen_stock_total': safe_float(base.get('margen_stock_total', 0)),
        'ventas_unidades_total': ventas_unidades,
        'compras_unidades_total': safe_float(base.get('compras_unidades_total', 0)),
        'rotacion_total': rotacion_total,
        'cobertura_total': cobertura_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'rubro': str(rubro or ''),
        'incluir_inactivos': bool(incluir_inactivos),
    }


def compras_reporte_por_proveedor(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    proveedor: str = '',
    rubro: str = '',
) -> dict[str, Any]:
    _productos_ensure_root(app)
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    proveedor_sel = str(proveedor or '').strip().casefold()
    rubro_sel = str(rubro or '').strip().casefold()

    ag: dict[tuple[str, str], dict[str, Any]] = {}
    compras_count = 0
    cantidad_total = 0.0
    base_total = 0.0
    iva_total = 0.0
    monto_total = 0.0

    for item in list((getattr(app, 'compras', {}) or {}).get('items', []) or []):
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        ok_fecha, fecha_dt = _stock_fecha_en_rango(item.get('fecha', ''), desde_dt, hasta_dt)
        if not ok_fecha:
            continue
        proveedor_nombre = str(item.get('proveedor', '') or '').strip()
        if proveedor_sel and proveedor_sel != 'todos' and proveedor_nombre.casefold() != proveedor_sel:
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('descripcion', ''),
        ) or {}
        rubro_row = str(producto.get('rubro', '') or '').strip()
        rubro_cmp = rubro_row.casefold() if rubro_row else '(sin rubro)'
        if rubro_sel and rubro_sel != 'todos' and rubro_cmp != rubro_sel:
            continue
        prov_norm = solo_digitos(str(item.get('prov_cuit', '') or ''))
        clave = (prov_norm, proveedor_nombre or 'Sin proveedor')
        qty = safe_float(item.get('cantidad', 0))
        costo_u = safe_float(item.get('costo_unitario', 0))
        base = safe_float(item.get('costo_total', qty * costo_u))
        iva = safe_float(item.get('iva_monto_compra', 0))
        total = safe_float(item.get('prov_monto', base + iva))
        pedido = str(item.get('pedido', '') or '').strip() or f"COMPRA-{int(item.get('id') or 0)}"
        codigo = str(producto.get('codigo_interno', '') or item.get('codigo', '') or '').strip()
        descripcion = str(producto.get('descripcion', '') or item.get('descripcion', '') or '').strip()
        g = ag.setdefault(clave, {
            'proveedor': proveedor_nombre or 'Sin proveedor',
            'cuit': prov_norm,
            'compras': 0,
            'pedidos': set(),
            'productos': set(),
            'rubros': set(),
            'cantidad': 0.0,
            'costo_base': 0.0,
            'iva': 0.0,
            'costo_total': 0.0,
            'ultima_fecha': '',
            'ultima_fecha_dt': None,
        })
        g['compras'] += 1
        g['pedidos'].add(pedido)
        if codigo or descripcion:
            g['productos'].add((codigo, descripcion))
        if rubro_row:
            g['rubros'].add(rubro_row)
        g['cantidad'] += qty
        g['costo_base'] += base
        g['iva'] += iva
        g['costo_total'] += total
        if g.get('ultima_fecha_dt') is None or (fecha_dt is not None and fecha_dt >= g.get('ultima_fecha_dt')):
            g['ultima_fecha_dt'] = fecha_dt
            g['ultima_fecha'] = str(item.get('fecha', '') or '')
        compras_count += 1
        cantidad_total += qty
        base_total += base
        iva_total += iva
        monto_total += total

    rows = []
    for item in ag.values():
        rows.append({
            'proveedor': item['proveedor'],
            'cuit': item['cuit'],
            'compras': int(item['compras'] or 0),
            'pedidos': len(item.get('pedidos') or set()),
            'productos': len(item.get('productos') or set()),
            'rubros': len(item.get('rubros') or set()),
            'cantidad': safe_float(item.get('cantidad', 0)),
            'costo_base': safe_float(item.get('costo_base', 0)),
            'iva': safe_float(item.get('iva', 0)),
            'costo_total': safe_float(item.get('costo_total', 0)),
            'ultima_fecha': str(item.get('ultima_fecha', '') or ''),
        })
    rows = sorted(rows, key=lambda x: (-safe_float(x.get('costo_total', 0)), str(x.get('proveedor', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_compras': compras_count,
        'cantidad_proveedores': len(rows),
        'cantidad_total': cantidad_total,
        'costo_base_total': base_total,
        'iva_total': iva_total,
        'costo_total': monto_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'proveedor': str(proveedor or ''),
        'rubro': str(rubro or ''),
    }


def compras_reporte_por_periodo(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    tipo: str = 'Mensual',
    proveedor: str = '',
    rubro: str = '',
) -> dict[str, Any]:
    _productos_ensure_root(app)
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    proveedor_sel = str(proveedor or '').strip().casefold()
    rubro_sel = str(rubro or '').strip().casefold()
    tipo_norm = str(tipo or 'Mensual').strip()

    ag: dict[str, dict[str, Any]] = {}
    compras_count = 0
    cantidad_total = 0.0
    base_total = 0.0
    iva_total = 0.0
    monto_total = 0.0

    def _periodo_label(fecha_dt: _dt.date | None) -> tuple[str, str]:
        if fecha_dt is None:
            return ('SIN_FECHA', 'Sin fecha')
        if tipo_norm == 'Anual':
            clave = f"{fecha_dt.year:04d}"
            label = clave
        elif tipo_norm == 'Semestral':
            semestre = 1 if fecha_dt.month <= 6 else 2
            clave = f"{fecha_dt.year:04d}-S{semestre}"
            label = f"{fecha_dt.year:04d} - Semestre {semestre}"
        else:
            clave = f"{fecha_dt.year:04d}-{fecha_dt.month:02d}"
            label = fecha_dt.strftime('%m/%Y')
        return clave, label

    for item in list((getattr(app, 'compras', {}) or {}).get('items', []) or []):
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        ok_fecha, fecha_dt = _stock_fecha_en_rango(item.get('fecha', ''), desde_dt, hasta_dt)
        if not ok_fecha:
            continue
        proveedor_nombre = str(item.get('proveedor', '') or '').strip()
        if proveedor_sel and proveedor_sel != 'todos' and proveedor_nombre.casefold() != proveedor_sel:
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('descripcion', ''),
        ) or {}
        rubro_row = str(producto.get('rubro', '') or '').strip()
        rubro_cmp = rubro_row.casefold() if rubro_row else '(sin rubro)'
        if rubro_sel and rubro_sel != 'todos' and rubro_cmp != rubro_sel:
            continue
        qty = safe_float(item.get('cantidad', 0))
        costo_u = safe_float(item.get('costo_unitario', 0))
        base = safe_float(item.get('costo_total', qty * costo_u))
        iva = safe_float(item.get('iva_monto_compra', 0))
        total = safe_float(item.get('prov_monto', base + iva))
        pedido = str(item.get('pedido', '') or '').strip() or f"COMPRA-{int(item.get('id') or 0)}"
        clave, label = _periodo_label(fecha_dt)
        g = ag.setdefault(clave, {
            'clave': clave,
            'label': label,
            'compras': 0,
            'pedidos': set(),
            'proveedores': set(),
            'rubros': set(),
            'cantidad': 0.0,
            'costo_base': 0.0,
            'iva': 0.0,
            'costo_total': 0.0,
        })
        g['compras'] += 1
        g['pedidos'].add(pedido)
        if proveedor_nombre:
            g['proveedores'].add(proveedor_nombre)
        if rubro_row:
            g['rubros'].add(rubro_row)
        g['cantidad'] += qty
        g['costo_base'] += base
        g['iva'] += iva
        g['costo_total'] += total
        compras_count += 1
        cantidad_total += qty
        base_total += base
        iva_total += iva
        monto_total += total

    orden = sorted(ag)
    rows = []
    for clave in orden:
        item = ag[clave]
        rows.append({
            'periodo': item['label'],
            'compras': int(item['compras'] or 0),
            'pedidos': len(item.get('pedidos') or set()),
            'proveedores': len(item.get('proveedores') or set()),
            'rubros': len(item.get('rubros') or set()),
            'cantidad': safe_float(item.get('cantidad', 0)),
            'costo_base': safe_float(item.get('costo_base', 0)),
            'iva': safe_float(item.get('iva', 0)),
            'costo_total': safe_float(item.get('costo_total', 0)),
        })
    return {
        'rows': rows,
        'cantidad_compras': compras_count,
        'cantidad_periodos': len(rows),
        'cantidad_total': cantidad_total,
        'costo_base_total': base_total,
        'iva_total': iva_total,
        'costo_total': monto_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'tipo': tipo_norm,
        'proveedor': str(proveedor or ''),
        'rubro': str(rubro or ''),
    }


def compras_reporte_por_rubro(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    proveedor: str = '',
    rubro: str = '',
) -> dict[str, Any]:
    _productos_ensure_root(app)
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    proveedor_sel = str(proveedor or '').strip().casefold()
    rubro_sel = str(rubro or '').strip().casefold()

    ag: dict[str, dict[str, Any]] = {}
    compras_count = 0
    cantidad_total = 0.0
    base_total = 0.0
    iva_total = 0.0
    monto_total = 0.0

    for item in list((getattr(app, 'compras', {}) or {}).get('items', []) or []):
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        ok_fecha, fecha_dt = _stock_fecha_en_rango(item.get('fecha', ''), desde_dt, hasta_dt)
        if not ok_fecha:
            continue
        proveedor_nombre = str(item.get('proveedor', '') or '').strip()
        if proveedor_sel and proveedor_sel != 'todos' and proveedor_nombre.casefold() != proveedor_sel:
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('descripcion', ''),
        ) or {}
        rubro_row = str(producto.get('rubro', '') or '').strip() or 'Sin rubro'
        rubro_cmp = rubro_row.casefold()
        if rubro_sel and rubro_sel != 'todos' and rubro_cmp != rubro_sel:
            continue
        qty = safe_float(item.get('cantidad', 0))
        costo_u = safe_float(item.get('costo_unitario', 0))
        base = safe_float(item.get('costo_total', qty * costo_u))
        iva = safe_float(item.get('iva_monto_compra', 0))
        total = safe_float(item.get('prov_monto', base + iva))
        pedido = str(item.get('pedido', '') or '').strip() or f"COMPRA-{int(item.get('id') or 0)}"
        codigo = str(producto.get('codigo_interno', '') or item.get('codigo', '') or '').strip()
        descripcion = str(producto.get('descripcion', '') or item.get('descripcion', '') or '').strip()
        g = ag.setdefault(rubro_row, {
            'rubro': rubro_row,
            'compras': 0,
            'pedidos': set(),
            'proveedores': set(),
            'productos': set(),
            'cantidad': 0.0,
            'costo_base': 0.0,
            'iva': 0.0,
            'costo_total': 0.0,
            'ultima_fecha': '',
            'ultima_fecha_dt': None,
        })
        g['compras'] += 1
        g['pedidos'].add(pedido)
        if proveedor_nombre:
            g['proveedores'].add(proveedor_nombre)
        if codigo or descripcion:
            g['productos'].add((codigo, descripcion))
        g['cantidad'] += qty
        g['costo_base'] += base
        g['iva'] += iva
        g['costo_total'] += total
        if g.get('ultima_fecha_dt') is None or (fecha_dt is not None and fecha_dt >= g.get('ultima_fecha_dt')):
            g['ultima_fecha_dt'] = fecha_dt
            g['ultima_fecha'] = str(item.get('fecha', '') or '')
        compras_count += 1
        cantidad_total += qty
        base_total += base
        iva_total += iva
        monto_total += total

    rows = []
    for item in ag.values():
        rows.append({
            'rubro': item['rubro'],
            'compras': int(item['compras'] or 0),
            'pedidos': len(item.get('pedidos') or set()),
            'proveedores': len(item.get('proveedores') or set()),
            'productos': len(item.get('productos') or set()),
            'cantidad': safe_float(item.get('cantidad', 0)),
            'costo_base': safe_float(item.get('costo_base', 0)),
            'iva': safe_float(item.get('iva', 0)),
            'costo_total': safe_float(item.get('costo_total', 0)),
            'ultima_fecha': str(item.get('ultima_fecha', '') or ''),
        })
    rows = sorted(rows, key=lambda x: (-safe_float(x.get('costo_total', 0)), str(x.get('rubro', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_compras': compras_count,
        'cantidad_rubros': len(rows),
        'cantidad_total': cantidad_total,
        'costo_base_total': base_total,
        'iva_total': iva_total,
        'costo_total': monto_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'proveedor': str(proveedor or ''),
        'rubro': str(rubro or ''),
    }



def _caja_mov_sort_key(mv: dict[str, Any]) -> tuple[_dt.date, int]:
    fecha_dt = parse_fecha_ddmmyyyy(str((mv or {}).get('fecha', '') or ''))
    fecha = fecha_dt.date() if fecha_dt is not None else _dt.date.min
    try:
        mid = int((mv or {}).get('id', 0) or 0)
    except Exception:
        mid = 0
    return (fecha, mid)


def _caja_mov_categoria(mv: dict[str, Any]) -> str:
    ref = str((mv or {}).get('ref', '') or '').strip().upper()
    if ref.startswith('FACTURA:'):
        return 'Ventas contado'
    if ref.startswith('RECIBO:'):
        return 'Recibos efectivo'
    if ref.startswith('CAJA_PROV_EFECTIVO:'):
        return 'Pagos proveedores efectivo'
    if not ref:
        return 'Manuales'
    return 'Otros'


def _periodo_label_generico(fecha_dt: _dt.date | None, tipo: str = 'Mensual') -> tuple[str, str]:
    tipo_norm = str(tipo or 'Mensual').strip() or 'Mensual'
    if fecha_dt is None:
        return ('SIN_FECHA', 'Sin fecha')
    if tipo_norm == 'Anual':
        clave = f"{fecha_dt.year:04d}"
        return (clave, clave)
    if tipo_norm == 'Semestral':
        semestre = 1 if fecha_dt.month <= 6 else 2
        clave = f"{fecha_dt.year:04d}-S{semestre}"
        return (clave, f"{fecha_dt.year:04d} - Semestre {semestre}")
    clave = f"{fecha_dt.year:04d}-{fecha_dt.month:02d}"
    return (clave, fecha_dt.strftime('%m/%Y'))


def caja_resumen_operativo(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
) -> dict[str, Any]:
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    movs = sorted(list((getattr(app, 'caja', {}) or {}).get('movs', []) or []), key=_caja_mov_sort_key)

    saldo_inicial = 0.0
    saldo_actual_total = 0.0
    ingresos = 0.0
    egresos = 0.0
    cantidad = 0
    ag: dict[str, dict[str, Any]] = {}

    for mv in movs:
        debe = safe_float((mv or {}).get('debe', 0))
        haber = safe_float((mv or {}).get('haber', 0))
        delta = debe - haber
        saldo_actual_total += delta

        fecha_raw = str((mv or {}).get('fecha', '') or '').strip()
        fecha_dt = parse_fecha_ddmmyyyy(fecha_raw)
        fecha = fecha_dt.date() if fecha_dt is not None else None

        if desde_dt is not None and fecha is not None and fecha < desde_dt:
            saldo_inicial += delta
            continue
        if desde_dt is not None and fecha is None:
            continue
        if hasta_dt is not None and fecha is not None and fecha > hasta_dt:
            continue
        if hasta_dt is not None and fecha is None:
            continue

        ingresos += debe
        egresos += haber
        cantidad += 1
        categoria = _caja_mov_categoria(mv)
        g = ag.setdefault(categoria, {
            'categoria': categoria,
            'movimientos': 0,
            'ingresos': 0.0,
            'egresos': 0.0,
            'neto': 0.0,
        })
        g['movimientos'] += 1
        g['ingresos'] += debe
        g['egresos'] += haber
        g['neto'] += delta

    rows = sorted(ag.values(), key=lambda x: (-abs(safe_float(x.get('neto', 0))), str(x.get('categoria', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_movimientos': cantidad,
        'ingresos_total': ingresos,
        'egresos_total': egresos,
        'neto_total': ingresos - egresos,
        'saldo_inicial': saldo_inicial,
        'saldo_final': saldo_inicial + ingresos - egresos,
        'saldo_actual_total': saldo_actual_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
    }


def caja_reporte_por_periodo(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    tipo: str = 'Mensual',
) -> dict[str, Any]:
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    tipo_norm = str(tipo or 'Mensual').strip() or 'Mensual'
    movs = sorted(list((getattr(app, 'caja', {}) or {}).get('movs', []) or []), key=_caja_mov_sort_key)

    saldo_inicial = 0.0
    ag: dict[str, dict[str, Any]] = {}
    ingresos_total = 0.0
    egresos_total = 0.0
    cantidad_movimientos = 0

    for mv in movs:
        debe = safe_float((mv or {}).get('debe', 0))
        haber = safe_float((mv or {}).get('haber', 0))
        delta = debe - haber
        fecha_raw = str((mv or {}).get('fecha', '') or '').strip()
        fecha_dt_obj = parse_fecha_ddmmyyyy(fecha_raw)
        fecha = fecha_dt_obj.date() if fecha_dt_obj is not None else None

        if desde_dt is not None and fecha is not None and fecha < desde_dt:
            saldo_inicial += delta
            continue
        if desde_dt is not None and fecha is None:
            continue
        if hasta_dt is not None and fecha is not None and fecha > hasta_dt:
            continue
        if hasta_dt is not None and fecha is None:
            continue
        if fecha is None:
            continue

        clave, label = _periodo_label_generico(fecha, tipo_norm)
        g = ag.setdefault(clave, {
            'periodo': label,
            'movimientos': 0,
            'ingresos': 0.0,
            'egresos': 0.0,
            'neto': 0.0,
        })
        g['movimientos'] += 1
        g['ingresos'] += debe
        g['egresos'] += haber
        g['neto'] += delta
        ingresos_total += debe
        egresos_total += haber
        cantidad_movimientos += 1

    saldo_cursor = saldo_inicial
    rows = []
    for clave in sorted(ag):
        item = ag[clave]
        saldo_cursor += safe_float(item.get('neto', 0))
        row = {
            'periodo': item['periodo'],
            'movimientos': int(item.get('movimientos', 0) or 0),
            'ingresos': safe_float(item.get('ingresos', 0)),
            'egresos': safe_float(item.get('egresos', 0)),
            'neto': safe_float(item.get('neto', 0)),
            'saldo_cierre': saldo_cursor,
        }
        rows.append(row)
    return {
        'rows': rows,
        'cantidad_periodos': len(rows),
        'cantidad_movimientos': cantidad_movimientos,
        'ingresos_total': ingresos_total,
        'egresos_total': egresos_total,
        'neto_total': ingresos_total - egresos_total,
        'saldo_inicial': saldo_inicial,
        'saldo_final': saldo_cursor,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'tipo': tipo_norm,
    }


def _bancos_collect_rows(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    sentido: str = '',
    forma: str = '',
    texto: str = '',
) -> dict[str, Any]:
    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None
    sentido_sel = str(sentido or '').strip().casefold()
    forma_sel = str(forma or '').strip().casefold()
    texto_sel = str(texto or '').strip().casefold()

    cli_map = {}
    for cli in list(getattr(app, 'clientes', []) or []):
        if not isinstance(cli, dict):
            continue
        cli_map[solo_digitos(str(cli.get('cuit', '') or ''))] = str(cli.get('nombre', '') or '').strip()

    prov_map = {}
    prov_source = list(getattr(app, 'proveedores', []) or []) or list((getattr(app, 'provdb', {}) or {}).get('proveedores', []) or [])
    for prov in prov_source:
        if not isinstance(prov, dict):
            continue
        prov_map[solo_digitos(str(prov.get('cuit', '') or ''))] = str(prov.get('nombre', '') or '').strip()

    rows: list[dict[str, Any]] = []

    def _admitir(row: dict[str, Any]) -> bool:
        if sentido_sel and sentido_sel not in ('', 'todos') and str(row.get('sentido', '')).casefold() != sentido_sel.rstrip('s'):
            return False
        if forma_sel and forma_sel not in ('', 'todos') and str(row.get('forma', '')).casefold() != forma_sel:
            return False
        if texto_sel:
            blob = ' '.join([
                str(row.get('contraparte', '') or ''),
                str(row.get('detalle', '') or ''),
                str(row.get('ref', '') or ''),
                str(row.get('forma', '') or ''),
                str(row.get('banco', '') or ''),
            ]).casefold()
            if texto_sel not in blob:
                return False
        return True

    cli_rows = dict((getattr(app, 'recibos', {}) or {}).get('clientes', {}) or {})
    for cuit_norm, recibos in cli_rows.items():
        cli_norm = solo_digitos(str(cuit_norm or ''))
        contraparte = cli_map.get(cli_norm) or (f'Cliente {cli_norm}' if cli_norm else 'Cliente')
        for recibo in list(recibos or []):
            ref_base = str((recibo or {}).get('ref', '') or f"RECIBO:{cli_norm}:{int((recibo or {}).get('numero', 0) or 0)}").strip()
            for item in list((recibo or {}).get('items', []) or []):
                forma_row = str((item or {}).get('forma_pago', '') or '').strip() or 'Sin forma'
                if forma_row.casefold() == 'efectivo':
                    continue
                fecha_row = str((item or {}).get('fecha', '') or (recibo or {}).get('fecha', '') or '').strip()
                fecha_dt_obj = parse_fecha_ddmmyyyy(fecha_row)
                fecha = fecha_dt_obj.date() if fecha_dt_obj is not None else None
                if desde_dt is not None and (fecha is None or fecha < desde_dt):
                    continue
                if hasta_dt is not None and (fecha is None or fecha > hasta_dt):
                    continue
                row = {
                    'fecha': fecha_row,
                    'fecha_dt': fecha,
                    'sentido': 'ingreso',
                    'tipo': 'Cobro',
                    'forma': forma_row,
                    'banco': str((item or {}).get('cheque_banco', '') or '').strip(),
                    'contraparte': contraparte,
                    'detalle': str((item or {}).get('detalle', '') or '').strip(),
                    'ref': ref_base,
                    'monto': safe_float((item or {}).get('monto', 0)),
                    'origen': 'Recibos',
                }
                if _admitir(row):
                    rows.append(row)

    prov_rows = dict((getattr(app, 'provdb', {}) or {}).get('data', {}) or {})
    for prov_norm, obj in prov_rows.items():
        prov_digits = solo_digitos(str(prov_norm or ''))
        contraparte = prov_map.get(prov_digits) or (f'Proveedor {prov_digits}' if prov_digits else 'Proveedor')
        for pago in list((obj or {}).get('pagos', []) or []):
            forma_row = str((pago or {}).get('forma', '') or '').strip() or 'Sin forma'
            if forma_row.casefold() == 'efectivo':
                continue
            fecha_row = str((pago or {}).get('fecha', '') or '').strip()
            fecha_dt_obj = parse_fecha_ddmmyyyy(fecha_row)
            fecha = fecha_dt_obj.date() if fecha_dt_obj is not None else None
            if desde_dt is not None and (fecha is None or fecha < desde_dt):
                continue
            if hasta_dt is not None and (fecha is None or fecha > hasta_dt):
                continue
            row = {
                'fecha': fecha_row,
                'fecha_dt': fecha,
                'sentido': 'egreso',
                'tipo': 'Pago',
                'forma': forma_row,
                'banco': '',
                'contraparte': contraparte,
                'detalle': str((pago or {}).get('detalle', '') or '').strip(),
                'ref': str((pago or {}).get('ref', '') or '').strip(),
                'monto': safe_float((pago or {}).get('monto', 0)),
                'origen': 'Proveedores',
            }
            if _admitir(row):
                rows.append(row)

    rows = sorted(
        rows,
        key=lambda x: (
            x.get('fecha_dt') or _dt.date.min,
            str(x.get('fecha', '') or ''),
            str(x.get('contraparte', '') or '').casefold(),
            str(x.get('detalle', '') or '').casefold(),
        ),
        reverse=True,
    )
    ingresos_total = sum(safe_float(r.get('monto', 0)) for r in rows if str(r.get('sentido', '')).casefold() == 'ingreso')
    egresos_total = sum(safe_float(r.get('monto', 0)) for r in rows if str(r.get('sentido', '')).casefold() == 'egreso')
    return {
        'rows': rows,
        'cantidad_movimientos': len(rows),
        'cantidad_ingresos': sum(1 for r in rows if str(r.get('sentido', '')).casefold() == 'ingreso'),
        'cantidad_egresos': sum(1 for r in rows if str(r.get('sentido', '')).casefold() == 'egreso'),
        'ingresos_total': ingresos_total,
        'egresos_total': egresos_total,
        'neto_total': ingresos_total - egresos_total,
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'sentido': str(sentido or ''),
        'forma': str(forma or ''),
        'texto': str(texto or ''),
    }


def bancos_formas_disponibles(app) -> list[str]:
    data = _bancos_collect_rows(app)
    formas = sorted({str(row.get('forma', '') or '').strip() for row in list(data.get('rows', []) or []) if str(row.get('forma', '') or '').strip()}, key=lambda x: x.casefold())
    return formas


def bancos_reporte_movimientos(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    sentido: str = '',
    forma: str = '',
    texto: str = '',
) -> dict[str, Any]:
    return _bancos_collect_rows(app, fecha_desde=fecha_desde, fecha_hasta=fecha_hasta, sentido=sentido, forma=forma, texto=texto)


def bancos_reporte_por_contraparte(
    app,
    *,
    fecha_desde: str = '',
    fecha_hasta: str = '',
    sentido: str = '',
    forma: str = '',
    texto: str = '',
) -> dict[str, Any]:
    data = _bancos_collect_rows(app, fecha_desde=fecha_desde, fecha_hasta=fecha_hasta, sentido=sentido, forma=forma, texto=texto)
    ag: dict[str, dict[str, Any]] = {}
    for row in list(data.get('rows', []) or []):
        contraparte = str(row.get('contraparte', '') or '').strip() or 'Sin contraparte'
        g = ag.setdefault(contraparte, {
            'contraparte': contraparte,
            'movimientos': 0,
            'formas': set(),
            'ingresos': 0.0,
            'egresos': 0.0,
            'neto': 0.0,
            'ultima_fecha': '',
            'ultima_fecha_dt': None,
        })
        monto = safe_float(row.get('monto', 0))
        g['movimientos'] += 1
        if str(row.get('forma', '') or '').strip():
            g['formas'].add(str(row.get('forma', '') or '').strip())
        if str(row.get('sentido', '')).casefold() == 'ingreso':
            g['ingresos'] += monto
        else:
            g['egresos'] += monto
        g['neto'] = g['ingresos'] - g['egresos']
        fecha_dt = row.get('fecha_dt')
        if g.get('ultima_fecha_dt') is None or (fecha_dt is not None and fecha_dt >= g.get('ultima_fecha_dt')):
            g['ultima_fecha_dt'] = fecha_dt
            g['ultima_fecha'] = str(row.get('fecha', '') or '')
    rows = []
    for item in ag.values():
        rows.append({
            'contraparte': item['contraparte'],
            'movimientos': int(item.get('movimientos', 0) or 0),
            'formas': ', '.join(sorted(item.get('formas') or set(), key=lambda x: x.casefold())),
            'ingresos': safe_float(item.get('ingresos', 0)),
            'egresos': safe_float(item.get('egresos', 0)),
            'neto': safe_float(item.get('neto', 0)),
            'ultima_fecha': str(item.get('ultima_fecha', '') or ''),
        })
    rows = sorted(rows, key=lambda x: (-abs(safe_float(x.get('neto', 0))), str(x.get('contraparte', '')).casefold()))
    return {
        'rows': rows,
        'cantidad_contrapartes': len(rows),
        'cantidad_movimientos': int(data.get('cantidad_movimientos', 0) or 0),
        'ingresos_total': safe_float(data.get('ingresos_total', 0)),
        'egresos_total': safe_float(data.get('egresos_total', 0)),
        'neto_total': safe_float(data.get('neto_total', 0)),
        'fecha_desde': str(fecha_desde or ''),
        'fecha_hasta': str(fecha_hasta or ''),
        'sentido': str(sentido or ''),
        'forma': str(forma or ''),
        'texto': str(texto or ''),
    }

def _compras_por_id(app) -> dict[int, dict[str, Any]]:
    out: dict[int, dict[str, Any]] = {}
    compras = getattr(app, 'compras', {}) or {}
    for item in list(compras.get('items', []) or []):
        if not isinstance(item, dict):
            continue
        try:
            cid = int(item.get('id') or 0)
        except Exception:
            cid = 0
        if cid > 0:
            out[cid] = item
    return out


def _costos_recalcular_desde_historial(app) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    stock_root = _stock_ensure_root(app)
    compra_map = _compras_por_id(app)
    # El stock actual se acumula en la misma pasada del historial. Antes, al
    # valorizar cada producto se llamaba stock_get_actual(), que volvía a
    # normalizar, ordenar y recorrer TODO el historial por cada producto.
    # Con miles de productos/movimientos esto convertía el refresco de costos
    # posterior a un remito en un cuello de botella cuadrático.
    stock_actual_por_producto: dict[int, float] = {}
    estados: dict[int, dict[str, float]] = {}
    for item in root.get('items', []) or []:
        try:
            pid = int(item.get('id') or 0)
        except Exception:
            pid = 0
        if pid <= 0:
            continue
        estados[pid] = {'saldo': 0.0, 'promedio': 0.0, 'ultima_compra': 0.0, 'reposicion': 0.0}
    for mov in sorted(stock_root.get('movs', []) or [], key=_stock_sort_key):
        try:
            pid = int(mov.get('producto_id') or 0)
        except Exception:
            pid = 0
        if pid <= 0 or pid not in estados:
            continue
        estado = estados[pid]
        saldo = safe_float(estado.get('saldo', 0))
        qty = safe_float(mov.get('cantidad', 0))
        # stock_get_actual históricamente suma cantidad de cada movimiento,
        # incluso cuando el tipo es AJUSTE; mantener exactamente esa semántica.
        stock_actual_por_producto[pid] = safe_float(stock_actual_por_producto.get(pid, 0.0)) + qty
        tipo = str(mov.get('tipo', '') or '').strip().upper()
        origen_tipo = str(mov.get('origen_tipo', '') or '').strip().upper()
        if tipo == 'AJUSTE':
            estado['saldo'] = safe_float(mov.get('stock_final', saldo + qty))
            continue
        if origen_tipo == 'COMPRA':
            try:
                compra_id = int(str(mov.get('origen_id', '') or '0'))
            except Exception:
                compra_id = 0
            compra = compra_map.get(compra_id) or {}
            costo = safe_float(compra.get('costo_unitario', compra.get('costo', 0)))
            if qty > 0 and costo > 0:
                denom = saldo + qty
                if denom > 0:
                    estado['promedio'] = (((saldo * safe_float(estado.get('promedio', 0))) + (qty * costo)) / denom)
                else:
                    estado['promedio'] = costo
                estado['ultima_compra'] = costo
                estado['reposicion'] = costo
            estado['saldo'] = saldo + qty
            continue
        estado['saldo'] = saldo + qty
    now = _dt.datetime.now().isoformat(timespec='seconds')
    total_inmovilizado = 0.0
    for item in root.get('items', []) or []:
        try:
            pid = int(item.get('id') or 0)
        except Exception:
            pid = 0
        estado = estados.get(pid, {})
        costo_compra = safe_float(estado.get('ultima_compra', item.get('costo_compra', 0)))
        costo_promedio = safe_float(estado.get('promedio', item.get('costo_promedio', 0)))
        costo_reposicion = safe_float(estado.get('reposicion', item.get('costo_reposicion', costo_compra)))
        if costo_promedio <= 0 and costo_compra > 0:
            costo_promedio = costo_compra
        if costo_reposicion <= 0 and costo_compra > 0:
            costo_reposicion = costo_compra
        costo_lista_base = _producto_precio_base_desde_listas(app, item)
        if costo_compra <= 0 and costo_lista_base > 0:
            costo_compra = costo_lista_base
        if costo_promedio <= 0 and costo_lista_base > 0:
            costo_promedio = costo_lista_base
        if costo_reposicion <= 0 and costo_lista_base > 0:
            costo_reposicion = costo_lista_base
        item['costo_compra'] = costo_compra
        item['costo_promedio'] = costo_promedio
        item['costo_reposicion'] = costo_reposicion
        item['costo_manual'] = safe_float(item.get('costo_manual', 0))
        item['usar_costo_manual'] = bool(item.get('usar_costo_manual', False))
        item['actualizado'] = str(item.get('actualizado', '') or now)
        try:
            total_inmovilizado += safe_float(stock_actual_por_producto.get(pid, 0.0)) * producto_costo_unitario(app, item, prefer_manual=True)
        except Exception:
            pass
    return {'ok': True, 'total_inmovilizado': total_inmovilizado}


def _factura_costear_items(app, rec: dict[str, Any], data: dict[str, Any]) -> dict[str, Any]:
    items = list(rec.get('items') or data.get('items') or [])
    total_venta = 0.0
    total_costo = 0.0
    detalle: list[dict[str, Any]] = []
    for idx, item in enumerate(items, start=1):
        prod = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('desc', '') or item.get('descripcion', ''),
        )
        qty = safe_float(item.get('qty', item.get('cantidad', 0)))
        unit = safe_float(item.get('unit', item.get('precio_unitario', 0)))
        venta = qty * unit
        costo_unit = producto_costo_unitario(app, prod, prefer_manual=True)
        costo_total = qty * costo_unit
        margen = venta - costo_total
        margen_pct = (margen / venta * 100.0) if venta > 0 else 0.0
        item['costo_unitario'] = costo_unit
        item['costo_total'] = costo_total
        item['margen_estimado'] = margen
        item['margen_estimado_pct'] = margen_pct
        item['costo_fuente'] = producto_costo_fuente(app, prod, prefer_manual=True) if prod else ''
        if prod is not None:
            try:
                item['producto_id'] = int(prod.get('id') or 0)
            except Exception:
                pass
        detalle.append({
            'item_index': idx,
            'codigo': str(item.get('codigo', '') or '').strip(),
            'descripcion': str(item.get('desc', '') or item.get('descripcion', '') or '').strip(),
            'qty': qty,
            'venta_neta': venta,
            'costo_unitario': costo_unit,
            'costo_total': costo_total,
            'margen_estimado': margen,
            'margen_estimado_pct': margen_pct,
            'costo_fuente': item.get('costo_fuente', ''),
            'producto_id': int(item.get('producto_id') or 0) if item.get('producto_id') is not None else 0,
        })
        total_venta += venta
        total_costo += costo_total
    margen_total = total_venta - total_costo
    margen_pct_total = (margen_total / total_venta * 100.0) if total_venta > 0 else 0.0
    rec['items'] = copy.deepcopy(items)
    rec['costos'] = {
        'venta_neta': total_venta,
        'costo_total': total_costo,
        'margen_estimado': margen_total,
        'margen_estimado_pct': margen_pct_total,
        'detalle': detalle,
    }
    return rec['costos']


def svc_producto_guardar(app, payload: dict[str, Any], producto_id: int | None = None) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    snapshot = _snapshot_attr(app, 'productos')
    data = _producto_normalizar_payload(payload)
    # Compatibilidad: otros formularios antiguos que editan productos y no
    # envían campos de códigos de barras no deben borrar los ya existentes.
    if producto_id is not None and not any(k in (payload or {}) for k in ('codigo_barras', 'codigos_barras', 'codigos_barra')):
        _idx_prev, _item_prev = _producto_find_by_id(app, producto_id)
        if _item_prev is not None:
            _prev_codes = _producto_codigos_barras_normalizar(_item_prev.get('codigos_barras', _item_prev.get('codigos_barra', [])))
            _prev_primary = str(_item_prev.get('codigo_barras', '') or '').strip()
            if _prev_primary and _prev_primary not in _prev_codes:
                _prev_codes.insert(0, _prev_primary)
            data['codigos_barras'] = _prev_codes
            data['codigo_barras'] = _prev_codes[0] if _prev_codes else ''
    if not data['descripcion']:
        raise ValueError('La descripción es obligatoria.')

    # Los códigos de barras deben identificar un único producto en el catálogo.
    for barcode in data.get('codigos_barras', []):
        if _producto_barcode_existe(app, barcode, ignore_id=producto_id):
            raise ValueError(f'El código de barras {barcode} ya está asignado a otro producto o coincide con un código interno.')

    now = _dt.datetime.now().isoformat(timespec='seconds')
    if producto_id is None:
        if not data['codigo_interno']:
            data['codigo_interno'] = _producto_next_codigo(root)
        if _producto_codigo_existe(app, data['codigo_interno']):
            raise ValueError('Ya existe un producto con ese código interno.')
        meta = root.setdefault('_meta', {})
        try:
            next_id = int(meta.get('next_id', 1) or 1)
        except Exception:
            next_id = 1
        meta['next_id'] = next_id + 1
        item = {
            'id': next_id,
            'codigo_interno': data['codigo_interno'],
            'codigo_barras': data.get('codigo_barras', ''),
            'codigos_barras': list(data.get('codigos_barras', [])),
            'descripcion': data['descripcion'],
            'rubro': data['rubro'],
            'unidad': data['unidad'],
            'activo': bool(data['activo']),
            'obs': data['obs'],
            'costo_compra': safe_float(data.get('costo_compra', 0)),
            'costo_promedio': safe_float(data.get('costo_promedio', 0)),
            'costo_reposicion': safe_float(data.get('costo_reposicion', 0)),
            'costo_manual': safe_float(data.get('costo_manual', 0)),
            'usar_costo_manual': bool(data.get('usar_costo_manual', False)),
            'stock_minimo': safe_float(data.get('stock_minimo', 0)),
            'stock_maximo': safe_float(data.get('stock_maximo', 0)),
            'dias_sin_movimiento': int(max(0.0, safe_float(data.get('dias_sin_movimiento', 90)))) or 90,
            'creado': now,
            'actualizado': now,
        }
        root.setdefault('items', []).append(item)
    else:
        idx, item = _producto_find_by_id(app, producto_id)
        if idx < 0 or item is None:
            raise ValueError('Producto no encontrado.')
        pid = int(item.get('id') or 0)
        if not data['codigo_interno']:
            data['codigo_interno'] = str(item.get('codigo_interno', '') or '').strip() or _producto_next_codigo(root)
        if _producto_codigo_existe(app, data['codigo_interno'], ignore_id=pid):
            raise ValueError('Ya existe un producto con ese código interno.')
        item.update({
            'codigo_interno': data['codigo_interno'],
            'codigo_barras': data.get('codigo_barras', ''),
            'codigos_barras': list(data.get('codigos_barras', [])),
            'descripcion': data['descripcion'],
            'rubro': data['rubro'],
            'unidad': data['unidad'],
            'activo': bool(data['activo']),
            'obs': data['obs'],
            'costo_manual': safe_float(data.get('costo_manual', item.get('costo_manual', 0))),
            'usar_costo_manual': bool(data.get('usar_costo_manual', item.get('usar_costo_manual', False))),
            'stock_minimo': safe_float(data.get('stock_minimo', item.get('stock_minimo', 0))),
            'stock_maximo': safe_float(data.get('stock_maximo', item.get('stock_maximo', 0))),
            'dias_sin_movimiento': int(max(0.0, safe_float(data.get('dias_sin_movimiento', item.get('dias_sin_movimiento', 90))))) or 90,
            'actualizado': now,
        })
        item.setdefault('costo_compra', safe_float(data.get('costo_compra', item.get('costo_compra', 0))))
        item.setdefault('costo_promedio', safe_float(data.get('costo_promedio', item.get('costo_promedio', 0))))
        item.setdefault('costo_reposicion', safe_float(data.get('costo_reposicion', item.get('costo_reposicion', 0))))

    if data['rubro'] and data['rubro'] not in root['rubros']:
        root['rubros'].append(data['rubro'])
        root['rubros'] = sorted({str(x).strip() for x in root['rubros'] if str(x).strip()})
    if data['unidad'] and data['unidad'] not in root['unidades']:
        root['unidades'].append(data['unidad'])
        root['unidades'] = sorted({str(x).strip() for x in root['unidades'] if str(x).strip()})

    root['items'] = sorted(root.get('items', []), key=_producto_sort_key)
    _persist_service_rule(app, 'productos', snapshot=snapshot)
    return {'ok': True}


def svc_producto_eliminar(app, producto_id: int | None) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    idx, item = _producto_find_by_id(app, producto_id)
    if idx < 0 or item is None:
        raise ValueError('Producto no encontrado.')
    stock_root = _stock_ensure_root(app)
    if any(int(m.get('producto_id') or 0) == int(item.get('id') or 0) for m in (stock_root.get('movs', []) or [])):
        raise ValueError('No se puede eliminar el producto porque tiene movimientos de stock.')
    snapshot = _snapshot_attr(app, 'productos')
    borrado = copy.deepcopy(item)
    root['items'].pop(idx)
    _persist_service_rule(app, 'productos', snapshot=snapshot)
    return {'ok': True, 'producto': borrado}


def svc_producto_toggle_activo(app, producto_id: int | None, activo: bool | None = None) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    idx, item = _producto_find_by_id(app, producto_id)
    if idx < 0 or item is None:
        raise ValueError('Producto no encontrado.')
    snapshot = _snapshot_attr(app, 'productos')
    nuevo = (not bool(item.get('activo', True))) if activo is None else bool(activo)
    item['activo'] = nuevo
    item['actualizado'] = _dt.datetime.now().isoformat(timespec='seconds')
    _persist_service_rule(app, 'productos', snapshot=snapshot)
    return {'ok': True, 'activo': nuevo}


def svc_producto_guardar_catalogos(app, *, rubros: list[str] | None = None, unidades: list[str] | None = None) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    snapshot = _snapshot_attr(app, 'productos')
    if rubros is not None:
        root['rubros'] = sorted({str(x).strip() for x in (rubros or []) if str(x).strip()})
    if unidades is not None:
        vals = sorted({str(x).strip() for x in (unidades or []) if str(x).strip()})
        root['unidades'] = vals or ['UNIDAD']
    _persist_service_rule(app, 'productos', snapshot=snapshot)
    return {'ok': True}

def _stock_ensure_root(app) -> dict[str, Any]:
    root = getattr(app, 'stock_movimientos', None)
    if not isinstance(root, dict):
        root = {}
        app.stock_movimientos = root
    meta = root.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        root['_meta'] = meta
    meta.setdefault('next_id', 1)
    movs = root.setdefault('movs', [])
    if not isinstance(movs, list):
        movs = []
        root['movs'] = movs
    norm = []
    for row in movs:
        if not isinstance(row, dict):
            continue
        item = dict(row)
        try:
            item['id'] = int(item.get('id') or 0)
        except Exception:
            item['id'] = 0
        try:
            item['producto_id'] = int(item.get('producto_id') or 0)
        except Exception:
            item['producto_id'] = 0
        item['tipo'] = str(item.get('tipo', '') or '').strip().upper()
        item['fecha'] = str(item.get('fecha', '') or '').strip() or hoy_str()
        item['motivo'] = str(item.get('motivo', '') or '').strip()
        item['obs'] = str(item.get('obs', '') or '').strip()
        item['creado'] = str(item.get('creado', '') or '').strip()
        item['actualizado'] = str(item.get('actualizado', '') or '').strip()
        item['cantidad'] = safe_float(item.get('cantidad', 0))
        if item['tipo'] == 'AJUSTE' and item.get('ajuste_objetivo', None) is not None:
            item['ajuste_objetivo'] = safe_float(item.get('ajuste_objetivo', 0))
        item['stock_previo'] = safe_float(item.get('stock_previo', 0))
        item['stock_final'] = safe_float(item.get('stock_final', item['stock_previo'] + item['cantidad']))
        norm.append(item)
    root['movs'] = norm
    if norm:
        try:
            max_id = max(int(r.get('id') or 0) for r in norm)
        except Exception:
            max_id = 0
        meta['next_id'] = max(int(meta.get('next_id', 1) or 1), max_id + 1)
    return root


def _stock_fecha_key(fecha_txt: str) -> tuple[int, int, int, str]:
    d = parse_fecha_ddmmyyyy(str(fecha_txt or '').strip())
    if d is None:
        return (9999, 12, 31, str(fecha_txt or ''))
    return (int(d.year), int(d.month), int(d.day), str(fecha_txt or ''))


def _stock_sort_key(item: dict[str, Any]) -> tuple[Any, ...]:
    return (_stock_fecha_key(item.get('fecha', '')), int(item.get('id') or 0))


def _stock_build_map(app) -> dict[int, float]:
    root = _stock_ensure_root(app)
    current: dict[int, float] = {}
    for mov in sorted(root.get('movs', []) or [], key=_stock_sort_key):
        pid = int(mov.get('producto_id') or 0)
        current[pid] = safe_float(current.get(pid, 0)) + safe_float(mov.get('cantidad', 0))
    return current


def stock_get_actual(app, producto_id: int | None) -> float:
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    return safe_float(_stock_build_map(app).get(pid, 0))


def stock_listar_movimientos(app, producto_id: int | None = None) -> list[dict[str, Any]]:
    root = _stock_ensure_root(app)
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    rows = []
    for mov in sorted(root.get('movs', []) or [], key=_stock_sort_key, reverse=True):
        if pid and int(mov.get('producto_id') or 0) != pid:
            continue
        rows.append(copy.deepcopy(mov))
    return rows


def productos_alertas_stock(app, *, dias_sin_movimiento: int = 90) -> dict[str, Any]:
    root = _productos_ensure_root(app)
    dias_default = int(max(1, dias_sin_movimiento or 90))
    hoy = _dt.date.today()
    rows = []
    faltantes = 0
    minimo = 0
    sobrestock = 0
    sin_mov = 0
    for item in root.get('items', []) or []:
        try:
            pid = int(item.get('id') or 0)
        except Exception:
            pid = 0
        stock_actual = safe_float(stock_get_actual(app, pid)) if pid > 0 else 0.0
        stock_minimo = max(0.0, safe_float(item.get('stock_minimo', item.get('minimo_stock', 0))))
        stock_maximo = max(0.0, safe_float(item.get('stock_maximo', item.get('maximo_stock', 0))))
        dias_item = int(max(1, safe_float(item.get('dias_sin_movimiento', dias_default))))
        movs = stock_listar_movimientos(app, pid) if pid > 0 else []
        ultima_fecha = ''
        dias_ult = None
        if movs:
            ultima_fecha = str(movs[0].get('fecha', '') or '').strip()
            fecha_dt = None
            try:
                fecha_dt = _dt.datetime.strptime(ultima_fecha[:10], '%d/%m/%Y').date()
            except Exception:
                try:
                    fecha_dt = _dt.datetime.fromisoformat(ultima_fecha[:19]).date()
                except Exception:
                    fecha_dt = None
            if fecha_dt is not None:
                dias_ult = max(0, (hoy - fecha_dt).days)
        estado_alerta = []
        if stock_actual <= 0:
            faltantes += 1
            estado_alerta.append('FALTANTE')
        elif stock_minimo > 0 and stock_actual <= stock_minimo:
            minimo += 1
            estado_alerta.append('BAJO MÍNIMO')
        if stock_maximo > 0 and stock_actual > stock_maximo:
            sobrestock += 1
            estado_alerta.append('SOBRESTOCK')
        sin_mov_flag = (dias_ult is None) or (dias_ult >= dias_item)
        if sin_mov_flag:
            sin_mov += 1
            estado_alerta.append('SIN MOVIMIENTO')
        if not estado_alerta:
            continue
        rows.append({
            'producto_id': pid,
            'codigo_interno': str(item.get('codigo_interno', '') or ''),
            'descripcion': str(item.get('descripcion', '') or ''),
            'rubro': str(item.get('rubro', '') or ''),
            'stock_actual': stock_actual,
            'stock_minimo': stock_minimo,
            'stock_maximo': stock_maximo,
            'ultima_fecha': ultima_fecha,
            'dias_desde_ultimo_mov': dias_ult,
            'dias_sin_movimiento': dias_item,
            'alertas': estado_alerta,
        })
    rows.sort(key=lambda r: (0 if 'FALTANTE' in r.get('alertas', []) else 1, str(r.get('descripcion', '')).casefold()))
    return {
        'rows': rows,
        'faltantes': faltantes,
        'bajo_minimo': minimo,
        'sobrestock': sobrestock,
        'sin_movimiento': sin_mov,
        'total_alertas': len(rows),
    }


def _stock_recalcular_producto(app, producto_id: int | None) -> float:
    root = _stock_ensure_root(app)
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    rows = [m for m in (root.get('movs', []) or []) if int(m.get('producto_id') or 0) == pid]
    rows.sort(key=_stock_sort_key)
    saldo = 0.0
    for mov in rows:
        mov['stock_previo'] = saldo
        if str(mov.get('tipo', '') or '').strip().upper() == 'AJUSTE' and mov.get('ajuste_objetivo', None) is not None:
            objetivo = safe_float(mov.get('ajuste_objetivo', 0))
            mov['cantidad'] = objetivo - saldo
            saldo = objetivo
        else:
            saldo = safe_float(saldo) + safe_float(mov.get('cantidad', 0))
        mov['stock_final'] = saldo
        mov['actualizado'] = _dt.datetime.now().isoformat(timespec='seconds')
    return saldo


def _stock_recalcular_productos(app, producto_ids) -> dict[int, float]:
    """Recalcula varios productos en una sola pasada sobre el historial de stock.

    La versión individual filtra todos los movimientos por cada producto. Al emitir
    documentos con varios productos, eso multiplica el trabajo por cantidad de ítems.
    Esta variante agrupa una sola vez y conserva el orden cronológico por producto.
    """
    root = _stock_ensure_root(app)
    wanted = set()
    for value in (producto_ids or []):
        try:
            pid = int(value or 0)
        except Exception:
            pid = 0
        if pid > 0:
            wanted.add(pid)
    if not wanted:
        return {}
    grouped = {pid: [] for pid in wanted}
    for mov in (root.get('movs', []) or []):
        try:
            pid = int(mov.get('producto_id') or 0)
        except Exception:
            pid = 0
        if pid in grouped:
            grouped[pid].append(mov)
    stamp = _dt.datetime.now().isoformat(timespec='seconds')
    balances = {}
    for pid, rows in grouped.items():
        rows.sort(key=_stock_sort_key)
        saldo = 0.0
        for mov in rows:
            mov['stock_previo'] = saldo
            if str(mov.get('tipo', '') or '').strip().upper() == 'AJUSTE' and mov.get('ajuste_objetivo', None) is not None:
                objetivo = safe_float(mov.get('ajuste_objetivo', 0))
                mov['cantidad'] = objetivo - saldo
                saldo = objetivo
            else:
                saldo = safe_float(saldo) + safe_float(mov.get('cantidad', 0))
            mov['stock_final'] = saldo
            mov['actualizado'] = stamp
        balances[pid] = saldo
    return balances



def _producto_buscar_para_stock(app, *, producto_id: int | None = None, codigo: str = '', descripcion: str = '') -> dict[str, Any] | None:
    _productos_ensure_root(app)
    if producto_id is not None:
        _, item = _producto_find_by_id(app, producto_id)
        if item is not None:
            return item
    codigo_norm = _producto_norm_codigo(codigo).casefold()
    desc_norm = str(descripcion or '').strip().casefold()
    rows = list(getattr(app, 'productos', {}).get('items', []) or [])
    if codigo_norm:
        for item in rows:
            codigos = (
                str(item.get('codigo_interno', '') or '').strip(),
                str(item.get('codigo', '') or '').strip(),
                str(item.get('codigo_barras', '') or '').strip(),
            )
            for raw in codigos:
                if _producto_norm_codigo(raw).casefold() == codigo_norm:
                    return item
    if desc_norm:
        exact = [item for item in rows if str(item.get('descripcion', '') or '').strip().casefold() == desc_norm]
        if len(exact) == 1:
            return exact[0]
    return None



def _stock_next_id(root: dict[str, Any]) -> int:
    meta = root.setdefault('_meta', {})
    try:
        next_id = int(meta.get('next_id', 1) or 1)
    except Exception:
        next_id = 1
    meta['next_id'] = next_id + 1
    return next_id



def _stock_origin_movimientos(app, origen_tipo: str, origen_id: Any) -> list[dict[str, Any]]:
    root = _stock_ensure_root(app)
    tipo_norm = str(origen_tipo or '').strip().upper()
    origen_id_txt = str(origen_id)
    out = []
    for mov in (root.get('movs', []) or []):
        if str(mov.get('origen_tipo', '') or '').strip().upper() != tipo_norm:
            continue
        if str(mov.get('origen_id', '')) != origen_id_txt:
            continue
        out.append(mov)
    return out



def _stock_remover_origen(app, *, origen_tipo: str, origen_id: Any) -> list[dict[str, Any]]:
    root = _stock_ensure_root(app)
    tipo_norm = str(origen_tipo or '').strip().upper()
    origen_id_txt = str(origen_id)
    removidos = []
    restantes = []
    productos: set[int] = set()
    for mov in (root.get('movs', []) or []):
        if str(mov.get('origen_tipo', '') or '').strip().upper() == tipo_norm and str(mov.get('origen_id', '')) == origen_id_txt:
            removidos.append(copy.deepcopy(mov))
            try:
                productos.add(int(mov.get('producto_id') or 0))
            except Exception:
                pass
            continue
        restantes.append(mov)
    if removidos:
        root['movs'] = restantes
        for pid in productos:
            _stock_recalcular_producto(app, pid)
    return removidos



def _stock_agregar_movimiento_operacion(app, *, producto: dict[str, Any], tipo: str, cantidad: float, fecha: str = '', motivo: str = '', obs: str = '', origen_tipo: str = '', origen_id: Any = '') -> dict[str, Any]:
    root = _stock_ensure_root(app)
    pid = int(producto.get('id') or 0)
    if pid <= 0:
        raise ValueError('Producto inválido para stock.')
    origen_tipo = str(origen_tipo or '').strip().upper()
    origen_id_txt = str(origen_id)
    existentes = _stock_origin_movimientos(app, origen_tipo, origen_id_txt)
    if existentes:
        return existentes[0]
    current = stock_get_actual(app, pid)
    tipo_norm = str(tipo or '').strip().upper()
    qty = safe_float(cantidad)
    objetivo = None
    if tipo_norm == 'ENTRADA':
        qty = abs(qty)
    elif tipo_norm == 'SALIDA':
        qty = -abs(qty)
    elif tipo_norm == 'AJUSTE':
        objetivo = qty
        qty = objetivo - current
    mov = {
        'id': _stock_next_id(root),
        'producto_id': pid,
        'tipo': tipo_norm,
        'fecha': str(fecha or '').strip() or hoy_str(),
        'motivo': str(motivo or '').strip(),
        'obs': str(obs or '').strip(),
        'cantidad': qty,
        'stock_previo': current,
        'stock_final': current + qty,
        'creado': _dt.datetime.now().isoformat(timespec='seconds'),
        'actualizado': _dt.datetime.now().isoformat(timespec='seconds'),
        'auto': True,
        'origen_tipo': origen_tipo,
        'origen_id': origen_id_txt,
    }
    if objetivo is not None:
        mov['ajuste_objetivo'] = objetivo
    root.setdefault('movs', []).append(mov)
    _stock_recalcular_producto(app, pid)
    return mov



def _stock_sync_compra_items(app, items: list[dict[str, Any]] | None) -> dict[str, Any]:
    rows = list(items or [])
    warnings: list[str] = []
    applied: list[dict[str, Any]] = []
    for item in rows:
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        compra_id = int(item.get('id') or 0)
        if compra_id <= 0:
            continue
        if _stock_origin_movimientos(app, 'COMPRA', compra_id):
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('descripcion', ''),
        )
        if producto is None:
            warnings.append(f"Compra #{compra_id}: no se encontró producto para '{item.get('codigo', '') or item.get('descripcion', '')}'.")
            continue
        qty = safe_float(item.get('cantidad', 0))
        if qty <= 0:
            warnings.append(f"Compra #{compra_id}: la cantidad debe ser mayor a cero para impactar stock.")
            continue
        producto_id = int(producto.get('id') or 0)
        mov = _stock_agregar_movimiento_operacion(
            app,
            producto=producto,
            tipo='ENTRADA',
            cantidad=qty,
            fecha=str(item.get('fecha', '') or hoy_str()),
            motivo=f"Compra #{compra_id} - {str(item.get('proveedor', '') or '').strip()}",
            obs=str(item.get('descripcion', '') or '').strip(),
            origen_tipo='COMPRA',
            origen_id=compra_id,
        )
        item['producto_id'] = producto_id
        item['stock_aplicado'] = True
        item['stock_mov_id'] = int(mov.get('id') or 0)
        item['stock_actualizado'] = _dt.datetime.now().isoformat(timespec='seconds')
        applied.append({'compra_id': compra_id, 'movimiento_id': int(mov.get('id') or 0), 'producto_id': producto_id})
    return {'warnings': warnings, 'applied': applied}



def _stock_tipo_desde_comprobante(tipo_comprobante: str) -> str:
    tipo_txt = str(tipo_comprobante or '').strip().upper()
    if 'NOTA DE CRÉDITO' in tipo_txt:
        return 'ENTRADA'
    if 'FACTURA' in tipo_txt or 'NOTA DE DÉBITO' in tipo_txt or 'RECIBO' in tipo_txt:
        return 'SALIDA'
    return ''



def _stock_sync_factura_record(app, record: dict[str, Any], data: dict[str, Any]) -> dict[str, Any]:
    rec = record or {}
    mov_tipo = _stock_tipo_desde_comprobante(rec.get('tipo', '') or data.get('tipo', ''))
    warnings: list[str] = []
    applied: list[dict[str, Any]] = []
    items = list(data.get('items') or rec.get('items') or [])
    try:
        has_item_remito_markers = any(
            isinstance(item, dict) and (
                bool(item.get('stock_ya_impactado_por_remito', False))
                or int(item.get('origen_remito_id', 0) or 0) > 0
            )
            for item in items
        )
    except Exception:
        has_item_remito_markers = False
    try:
        has_remito_context = bool(
            data.get('omitir_stock_por_remito', False)
            or rec.get('omitir_stock_por_remito', False)
            or int(data.get('origen_remito_id', 0) or rec.get('origen_remito_id', 0) or 0) > 0
            or bool(list(data.get('origen_remitos_ids') or rec.get('origen_remitos_ids') or []))
        )
        # Compatibilidad: las facturas viejas de un único remito omitían todo el
        # stock. Las nuevas facturas mixtas traen marcados sólo los ítems de remito,
        # por eso no se debe omitir el stock de los ítems manuales.
        omitir_por_remito = bool(has_remito_context and not has_item_remito_markers)
    except Exception:
        omitir_por_remito = False
    try:
        omitir_por_os = bool(data.get('omitir_stock_por_orden_servicio', False) or rec.get('omitir_stock_por_orden_servicio', False) or str(data.get('origen_orden_servicio_uid', '') or rec.get('origen_orden_servicio_uid', '') or '').strip())
    except Exception:
        omitir_por_os = False
    if omitir_por_remito:
        rec['stock'] = {'tipo_movimiento': mov_tipo, 'movimientos': [], 'warnings': ['Stock omitido: factura vinculada a remito.']}
        return {'warnings': warnings, 'applied': applied, 'mov_tipo': mov_tipo}
    if not mov_tipo:
        rec['stock'] = {'tipo_movimiento': '', 'movimientos': [], 'warnings': []}
        return {'warnings': warnings, 'applied': applied, 'mov_tipo': mov_tipo}
    skipped_os_stock = 0
    skipped_remito_stock = 0
    for idx, item in enumerate(items, start=1):
        if isinstance(item, dict) and (
            bool(item.get('stock_ya_impactado_por_remito', False))
            or int(item.get('origen_remito_id', 0) or 0) > 0
        ):
            skipped_remito_stock += 1
            continue
        if isinstance(item, dict) and omitir_por_os and (
            bool(item.get('stock_ya_impactado_por_orden_servicio', False))
            or str(item.get('origen_orden_servicio_uid', '') or '').strip()
        ):
            skipped_os_stock += 1
            continue
        producto = _producto_buscar_para_stock(
            app,
            producto_id=item.get('producto_id'),
            codigo=item.get('codigo', ''),
            descripcion=item.get('desc', '') or item.get('descripcion', ''),
        )
        if producto is None:
            etiqueta = str(item.get('codigo', '') or item.get('desc', '') or item.get('descripcion', '') or f'ítem {idx}')
            warnings.append(f"Factura #{rec.get('id')}: no se encontró producto para '{etiqueta}'.")
            continue
        qty = safe_float(item.get('qty', item.get('cantidad', 0)))
        if qty <= 0:
            continue
        origen_id = f"{int(rec.get('id') or 0)}:{idx}"
        mov = _stock_agregar_movimiento_operacion(
            app,
            producto=producto,
            tipo=mov_tipo,
            cantidad=qty,
            fecha=str(rec.get('fecha', '') or data.get('fecha', '') or hoy_str()),
            motivo=f"{str(rec.get('tipo', '') or '').strip()} {str(rec.get('pto_vta', '') or '').strip()}-{str(rec.get('nro', '') or '').strip()}",
            obs=str(item.get('desc', '') or item.get('descripcion', '') or '').strip(),
            origen_tipo='FACTURA',
            origen_id=origen_id,
        )
        item['producto_id'] = int(producto.get('id') or 0)
        applied.append({
            'movimiento_id': int(mov.get('id') or 0),
            'producto_id': int(producto.get('id') or 0),
            'item_index': idx,
            'tipo': mov_tipo,
            'cantidad': qty,
        })
    if skipped_remito_stock:
        warnings.append(f"Stock omitido en {skipped_remito_stock} ítem(s): ya fueron impactados por remito.")
    if skipped_os_stock:
        warnings.append(f"Stock omitido en {skipped_os_stock} ítem(s): ya fueron impactados por orden de servicio.")
    rec['items'] = copy.deepcopy(items)
    rec['stock'] = {
        'tipo_movimiento': mov_tipo,
        'movimientos': copy.deepcopy(applied),
        'warnings': list(warnings),
    }
    return {'warnings': warnings, 'applied': applied, 'mov_tipo': mov_tipo}


def svc_stock_movimiento_guardar(app, *, producto_id: int | None, tipo: str, cantidad: float, fecha: str = '', motivo: str = '', obs: str = '') -> dict[str, Any]:
    _productos_ensure_root(app)
    root = _stock_ensure_root(app)
    idx, producto = _producto_find_by_id(app, producto_id)
    if idx < 0 or producto is None:
        raise ValueError('Producto no encontrado.')
    tipo_norm = str(tipo or '').strip().upper()
    if tipo_norm not in ('ENTRADA', 'SALIDA', 'AJUSTE'):
        raise ValueError('Tipo de movimiento inválido.')
    fecha = str(fecha or '').strip() or hoy_str()
    if parse_fecha_ddmmyyyy(fecha) is None:
        raise ValueError('La fecha debe estar en formato DD/MM/AAAA.')
    qty = safe_float(cantidad)
    if tipo_norm in ('ENTRADA', 'SALIDA') and qty <= 0:
        raise ValueError('La cantidad debe ser mayor a 0.')
    snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    current = stock_get_actual(app, int(producto.get('id') or 0))
    ajuste_objetivo = None
    if tipo_norm == 'ENTRADA':
        delta = abs(qty)
    elif tipo_norm == 'SALIDA':
        delta = -abs(qty)
    else:
        ajuste_objetivo = qty
        delta = qty - current
    meta = root.setdefault('_meta', {})
    try:
        next_id = int(meta.get('next_id', 1) or 1)
    except Exception:
        next_id = 1
    meta['next_id'] = next_id + 1
    now = _dt.datetime.now().isoformat(timespec='seconds')
    root.setdefault('movs', []).append({
        'id': next_id,
        'producto_id': int(producto.get('id') or 0),
        'tipo': tipo_norm,
        'fecha': fecha,
        'cantidad': delta,
        'ajuste_objetivo': ajuste_objetivo,
        'motivo': str(motivo or '').strip(),
        'obs': str(obs or '').strip(),
        'stock_previo': current,
        'stock_final': current + delta,
        'creado': now,
        'actualizado': now,
    })
    _stock_recalcular_producto(app, int(producto.get('id') or 0))
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'stock_movimientos': app.stock_movimientos, 'productos': app.productos})
    except Exception:
        app.stock_movimientos = snapshot
        app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'productos')
    return {'ok': True, 'stock_actual': stock_get_actual(app, int(producto.get('id') or 0)), 'producto': copy.deepcopy(producto)}


def svc_stock_movimiento_modificar(app, *, movimiento_id: int | None, tipo: str, cantidad: float, fecha: str = '', motivo: str = '', obs: str = '') -> dict[str, Any]:
    root = _stock_ensure_root(app)
    try:
        mid = int(movimiento_id or 0)
    except Exception:
        mid = 0
    idx = -1
    mov = None
    for i, row in enumerate(root.get('movs', []) or []):
        try:
            if int(row.get('id') or 0) == mid:
                idx = i
                mov = row
                break
        except Exception:
            continue
    if idx < 0 or mov is None:
        raise ValueError('Movimiento no encontrado.')

    tipo_norm = str(tipo or '').strip().upper()
    if tipo_norm not in ('ENTRADA', 'SALIDA', 'AJUSTE'):
        raise ValueError('Tipo de movimiento inválido.')
    fecha = str(fecha or '').strip() or hoy_str()
    if parse_fecha_ddmmyyyy(fecha) is None:
        raise ValueError('La fecha debe estar en formato DD/MM/AAAA.')
    qty = safe_float(cantidad)
    if tipo_norm in ('ENTRADA', 'SALIDA') and qty <= 0:
        raise ValueError('La cantidad debe ser mayor a 0.')

    snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    producto_id = int(mov.get('producto_id') or 0)
    current = stock_get_actual(app, producto_id)
    old_delta = safe_float(mov.get('cantidad', 0))
    stock_previo = safe_float(mov.get('stock_previo', current - old_delta))

    if tipo_norm == 'ENTRADA':
        delta = abs(qty)
        ajuste_objetivo = None
    elif tipo_norm == 'SALIDA':
        delta = -abs(qty)
        ajuste_objetivo = None
    else:
        delta = qty - stock_previo
        ajuste_objetivo = qty

    mov['tipo'] = tipo_norm
    mov['fecha'] = fecha
    mov['cantidad'] = delta
    mov['ajuste_objetivo'] = ajuste_objetivo
    mov['motivo'] = str(motivo or '').strip()
    mov['obs'] = str(obs or '').strip()
    mov['actualizado'] = _dt.datetime.now().isoformat(timespec='seconds')
    _stock_recalcular_producto(app, producto_id)
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'stock_movimientos': app.stock_movimientos, 'productos': app.productos})
    except Exception:
        app.stock_movimientos = snapshot
        app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'productos')
    return {'ok': True, 'movimiento': copy.deepcopy(mov), 'stock_actual': stock_get_actual(app, producto_id)}



def svc_stock_movimiento_eliminar(app, *, movimiento_id: int | None) -> dict[str, Any]:
    root = _stock_ensure_root(app)
    try:
        mid = int(movimiento_id or 0)
    except Exception:
        mid = 0
    idx = -1
    mov = None
    for i, row in enumerate(root.get('movs', []) or []):
        try:
            if int(row.get('id') or 0) == mid:
                idx = i
                mov = row
                break
        except Exception:
            continue
    if idx < 0 or mov is None:
        raise ValueError('Movimiento no encontrado.')
    snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    producto_id = int(mov.get('producto_id') or 0)
    deleted = copy.deepcopy(mov)
    root['movs'].pop(idx)
    _stock_recalcular_producto(app, producto_id)
    _persist_service_rule(app, 'stock_movimientos', snapshot=snapshot)
    return {'ok': True, 'movimiento': deleted, 'stock_actual': stock_get_actual(app, producto_id)}



def _buscar_cliente(app, cuit_norm: str) -> dict | None:
    key_txt = _stable_client_key(cuit_norm)
    if not key_txt:
        return None
    try:
        finder = getattr(app, '_cli_find_by_key', None)
        if callable(finder):
            row = finder(key_txt)
            if row is not None:
                return row
    except Exception:
        pass
    try:
        clientes = list(getattr(app, 'clientes', []) or [])
    except Exception:
        clientes = []
    for c in clientes:
        try:
            row_key = app._cli_key_for_record(c, ensure=False)
        except Exception:
            row_key = solo_digitos(c.get('cuit', '')) or str(c.get('_uid', '') or c.get('UID_INTERNO', '') or '').strip()
        if _stable_client_key(row_key) == key_txt:
            return c
    return None


def _buscar_proveedor(app, prov_norm: str = '', prov_nombre: str = '') -> dict | None:
    prov_norm = solo_digitos(prov_norm)
    try:
        proveedores = list(getattr(app, 'proveedores', []) or [])
    except Exception:
        proveedores = []

    if prov_norm:
        found = next((p for p in proveedores if solo_digitos(p.get('cuit', '')) == prov_norm), None)
        if found is not None:
            return found

    nombre_norm = str(prov_nombre or '').strip().lower()
    if nombre_norm:
        found = next((p for p in proveedores if str(p.get('nombre', '')).strip().lower() == nombre_norm), None)
        if found is not None:
            return found
    return None


def _compra_ref(item: dict[str, Any] | None) -> str:
    item = item or {}
    try:
        compra_id = int(item.get('id') or 0)
    except Exception:
        compra_id = 0
    return f"COMPRA:{compra_id}" if compra_id > 0 else ''


def _compra_doc_label(item: dict[str, Any] | None) -> str:
    item = item or {}
    desc = str(item.get('descripcion', '') or '').strip()
    codigo = str(item.get('codigo', '') or '').strip()
    if codigo and desc:
        return f"{codigo} - {desc}"
    return desc or codigo or f"Compra #{int(item.get('id') or 0)}"


def _compra_sync_proveedor_docs(app, items: list[dict[str, Any]] | None) -> dict[str, Any]:
    rows = list(items or [])
    warnings: list[str] = []
    applied: list[dict[str, Any]] = []
    provdb = getattr(app, 'provdb', None)
    if not isinstance(provdb, dict):
        provdb = {'_meta': {'next_doc': 1, 'next_pago': 1}, 'proveedores': list(getattr(app, 'proveedores', []) or []), 'data': {}}
        app.provdb = provdb
    provdb.setdefault('_meta', {}).setdefault('next_doc', 1)
    provdb.setdefault('_meta', {}).setdefault('next_pago', 1)
    provdb.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
    provdb.setdefault('data', {})
    now = _dt.datetime.now().isoformat(timespec='seconds')

    for item in rows:
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        try:
            compra_id = int(item.get('id') or 0)
        except Exception:
            compra_id = 0
        if compra_id <= 0:
            continue
        proveedor = _buscar_proveedor(app, prov_norm=str(item.get('prov_cuit', '') or ''), prov_nombre=str(item.get('proveedor', '') or ''))
        if not proveedor:
            warnings.append(f"Compra #{compra_id}: no se encontró proveedor para registrar la deuda.")
            continue
        prov_norm = solo_digitos(proveedor.get('cuit', ''))
        if not prov_norm:
            warnings.append(f"Compra #{compra_id}: el proveedor no tiene CUIT para registrar la deuda.")
            continue
        obj = provdb['data'].setdefault(prov_norm, {'docs': [], 'pagos': []})
        obj.setdefault('docs', [])
        obj.setdefault('pagos', [])

        ref = _compra_ref(item)
        existente = None
        for doc in list(obj.get('docs', []) or []):
            try:
                if str(doc.get('ref', '') or '').strip() == ref or int(doc.get('origen_compra_id', 0) or 0) == compra_id:
                    existente = doc
                    break
            except Exception:
                continue

        qty = safe_float(item.get('cantidad', 0))
        costo_u = safe_float(item.get('costo_unitario', 0))
        monto_base = safe_float(item.get('costo_total', 0))
        if monto_base <= 0 and qty > 0 and costo_u > 0:
            monto_base = qty * costo_u
        compra_con_iva = bool(item.get('compra_con_iva', item.get('con_iva', False)))
        iva_pct = safe_float(item.get('iva_pct_compra', item.get('iva_pct', 0))) if compra_con_iva else 0.0
        iva_monto = monto_base * (iva_pct / 100.0) if compra_con_iva and iva_pct > 0 else 0.0
        monto_doc = monto_base + iva_monto
        nro = str(item.get('pedido', '') or '').strip() or f"COMPRA-{compra_id}"
        fecha = str(item.get('fecha', '') or hoy_str())
        detalle = _compra_doc_label(item)

        if existente is None:
            did = int(provdb['_meta'].get('next_doc', 1) or 1)
            provdb['_meta']['next_doc'] = did + 1
            existente = {
                'id': did,
                'tipo': 'Factura',
                'fecha': fecha,
                'nro': nro,
                'monto': float(monto_doc),
                'monto_base': float(monto_base),
                'iva_pct': float(iva_pct),
                'iva_monto': float(iva_monto),
                'detalle': detalle,
                'pdf_path': '',
                'ref': ref,
                'auto_compra': True,
                'origen_tipo': 'COMPRA',
                'origen_compra_id': compra_id,
                'pedido': str(item.get('pedido', '') or '').strip(),
                'proveedor': str(item.get('proveedor', '') or '').strip(),
                'compra_con_iva': bool(compra_con_iva),
                'actualizado': now,
            }
            obj.setdefault('docs', []).append(existente)
        else:
            existente.update({
                'tipo': 'Factura',
                'fecha': fecha,
                'nro': nro,
                'monto': float(monto_doc),
                'monto_base': float(monto_base),
                'iva_pct': float(iva_pct),
                'iva_monto': float(iva_monto),
                'detalle': detalle,
                'ref': ref,
                'auto_compra': True,
                'origen_tipo': 'COMPRA',
                'origen_compra_id': compra_id,
                'pedido': str(item.get('pedido', '') or '').strip(),
                'proveedor': str(item.get('proveedor', '') or '').strip(),
                'compra_con_iva': bool(compra_con_iva),
                'actualizado': now,
            })

        item['prov_doc_id'] = int(existente.get('id') or 0)
        item['prov_cuit'] = prov_norm
        item['prov_impactado'] = True
        item['prov_actualizado'] = now
        item['compra_con_iva'] = bool(compra_con_iva)
        item['iva_pct_compra'] = float(iva_pct)
        item['iva_monto_compra'] = float(iva_monto)
        item['prov_monto'] = float(monto_doc)
        applied.append({
            'compra_id': compra_id,
            'proveedor_cuit': prov_norm,
            'doc_id': int(existente.get('id') or 0),
            'monto': float(monto_doc),
            'monto_base': float(monto_base),
            'iva_pct': float(iva_pct),
            'iva_monto': float(iva_monto),
        })
    return {'warnings': warnings, 'applied': applied}


def _compra_revertir_proveedor_docs(app, items: list[dict[str, Any]] | None) -> dict[str, Any]:
    rows = list(items or [])
    provdb = getattr(app, 'provdb', None)
    if not isinstance(provdb, dict):
        return {'removed': [], 'warnings': []}
    provdb.setdefault('data', {})
    removed: list[dict[str, Any]] = []
    warnings: list[str] = []

    for item in rows:
        try:
            compra_id = int(item.get('id') or 0)
        except Exception:
            compra_id = 0
        if compra_id <= 0:
            continue
        ref = _compra_ref(item)
        prov_norm = solo_digitos(str(item.get('prov_cuit', '') or ''))
        prov_keys = [prov_norm] if prov_norm else list((provdb.get('data', {}) or {}).keys())
        local_removed = False
        for key in list(prov_keys):
            obj = provdb.setdefault('data', {}).get(key) or {}
            docs = list(obj.get('docs', []) or [])
            out = []
            removed_here = []
            for doc in docs:
                try:
                    same = str(doc.get('ref', '') or '').strip() == ref or int(doc.get('origen_compra_id', 0) or 0) == compra_id
                except Exception:
                    same = False
                if same:
                    removed_here.append(doc)
                else:
                    out.append(doc)
            if removed_here:
                obj['docs'] = out
                for doc in removed_here:
                    removed.append({
                        'compra_id': compra_id,
                        'proveedor_cuit': key,
                        'doc_id': int(doc.get('id', 0) or 0),
                    })
                local_removed = True
        if not local_removed and bool(item.get('prov_impactado', False)):
            warnings.append(f"Compra #{compra_id}: no se encontró el comprobante automático del proveedor para revertir.")
        if local_removed:
            item['prov_doc_id'] = 0
            item['prov_impactado'] = False
    return {'removed': removed, 'warnings': warnings}


def _row_to_cheque_identity(row: dict | None) -> dict[str, str]:
    row = row or {}
    return {
        'numero': solo_digitos(str(row.get('NUMERO CHEQUE', ''))),
        'banco': str(row.get('BANCO', '') or '').strip().lower(),
        'cuit': solo_digitos(str(row.get('CUIT', ''))),
        'emision': str(row.get('FECHA EMISION', '') or '').strip(),
        'vencimiento': str(row.get('FECHA VENCIMIENTO', '') or '').strip(),
    }


def _recibo_item_matches_cheque_row(item: dict, row: dict | None) -> bool:
    row_id = _row_to_cheque_identity(row)
    if not row_id.get('numero'):
        return False
    if not es_forma_cheque(str(item.get('forma_pago', ''))):
        return False
    if solo_digitos(str(item.get('cheque_numero', ''))) != row_id['numero']:
        return False

    banco_item = str(item.get('cheque_banco', '') or '').strip().lower()
    if row_id.get('banco') and banco_item and banco_item != row_id['banco']:
        return False

    emision_item = str(item.get('cheque_emision', '') or '').strip()
    if row_id.get('emision') and emision_item and emision_item != row_id['emision']:
        return False

    venc_item = str(item.get('cheque_vencimiento', '') or '').strip()
    if row_id.get('vencimiento') and venc_item and venc_item != row_id['vencimiento']:
        return False
    return True




def _cierre_comercial_iter_facturas(app):
    src = getattr(app, 'facturas', {}) or {}
    if not isinstance(src, dict):
        return []
    rows: list[dict[str, Any]] = []
    for rec in list(src.get('consumidor_final', []) or []):
        if isinstance(rec, dict):
            rows.append(rec)
    cli_map = src.get('clientes', {}) or {}
    if isinstance(cli_map, dict):
        for items in cli_map.values():
            for rec in list(items or []):
                if isinstance(rec, dict):
                    rows.append(rec)
    return rows


def _cierre_comercial_scan(app) -> dict[str, Any]:
    out: dict[str, Any] = {
        'facturas_total': 0,
        'facturas_comercial_total': 0,
        'ventas_caja_esperadas': 0,
        'ventas_ctacte_esperadas': 0,
        'ventas_sin_impacto_manual': 0,
        'ventas_ctacte_sin_cuit': 0,
        'ventas_caja_faltantes': 0,
        'ventas_ctacte_faltantes': 0,
        'facturas_stock_requeridas': 0,
        'facturas_stock_faltantes': 0,
        'movimientos_stock_faltantes': 0,
        'facturas_costos_faltantes': 0,
        'compras_total': 0,
        'compras_compradas': 0,
        'compras_stock_faltante': 0,
        'compras_proveedor_faltante': 0,
        'compras_sin_proveedor': 0,
        'compras_proveedor_sin_cuit': 0,
        'fix_facturas_stock': [],
        'fix_facturas_costos': [],
        'fix_facturas_venta': [],
        'fix_compras_stock': [],
        'fix_compras_proveedor': [],
        'warnings': [],
    }
    seen_stock: set[int] = set()
    seen_costos: set[int] = set()
    seen_venta: set[int] = set()
    seen_compra_stock: set[int] = set()
    seen_compra_prov: set[int] = set()

    caja_refs = {
        str(mv.get('ref', '') or '').strip()
        for mv in list((getattr(app, 'caja', {}) or {}).get('movs', []) or [])
        if isinstance(mv, dict)
    }
    resumenes_clientes = dict((getattr(app, 'resumenes', {}) or {}).get('clientes', {}) or {})
    prov_data = dict((getattr(app, 'provdb', {}) or {}).get('data', {}) or {})

    for rec in _cierre_comercial_iter_facturas(app):
        out['facturas_total'] += 1
        try:
            rec_id = int(rec.get('id') or 0)
        except Exception:
            rec_id = 0
        items = list(rec.get('items') or [])
        tipo_stock = _stock_tipo_desde_comprobante(rec.get('tipo', ''))
        if tipo_stock:
            out['facturas_stock_requeridas'] += 1
            faltantes_mov = 0
            for idx, item in enumerate(items, start=1):
                qty = safe_float(item.get('qty', item.get('cantidad', 0)))
                if qty <= 0:
                    continue
                prod = _producto_buscar_para_stock(
                    app,
                    producto_id=item.get('producto_id'),
                    codigo=item.get('codigo', ''),
                    descripcion=item.get('desc', '') or item.get('descripcion', ''),
                )
                if prod is None:
                    continue
                origen_id = f"{rec_id}:{idx}" if rec_id > 0 else ''
                if not origen_id or not _stock_origin_movimientos(app, 'FACTURA', origen_id):
                    faltantes_mov += 1
            stock_meta = rec.get('stock') if isinstance(rec.get('stock'), dict) else {}
            if faltantes_mov > 0 or str(stock_meta.get('tipo_movimiento', '') or '').strip().upper() != tipo_stock:
                out['facturas_stock_faltantes'] += 1
                out['movimientos_stock_faltantes'] += faltantes_mov
                if rec_id not in seen_stock:
                    out['fix_facturas_stock'].append(rec)
                    seen_stock.add(rec_id)

        signo = _venta_signo_desde_comprobante(rec.get('tipo', ''))
        total = safe_float(rec.get('total', 0))
        if signo != 0 and abs(total) > 1e-9:
            out['facturas_comercial_total'] += 1
            costos = rec.get('costos') if isinstance(rec.get('costos'), dict) else {}
            detalle_costos = list(costos.get('detalle') or []) if isinstance(costos, dict) else []
            if (not costos) or (items and len(detalle_costos) != len(items)):
                out['facturas_costos_faltantes'] += 1
                if rec_id not in seen_costos:
                    out['fix_facturas_costos'].append(rec)
                    seen_costos.add(rec_id)

            cond = str(rec.get('cond_venta', '') or '').strip()
            venta_meta = rec.get('venta') if isinstance(rec.get('venta'), dict) else {}
            cuit_norm = solo_digitos(str(rec.get('cuit', '') or (rec.get('cliente_snapshot', {}) or {}).get('cuit', '')))
            if _venta_es_ctacte(cond):
                out['ventas_ctacte_esperadas'] += 1
                if not bool(rec.get('impactar_ctacte', True)):
                    out['ventas_sin_impacto_manual'] += 1
                elif not cuit_norm:
                    out['ventas_ctacte_sin_cuit'] += 1
                    if len(out['warnings']) < 50:
                        out['warnings'].append(f"Factura ID {rec_id}: cuenta corriente sin CUIT de cliente.")
                else:
                    obj = resumenes_clientes.get(cuit_norm) or {}
                    existe = False
                    for it in list(obj.get('items', []) or []):
                        try:
                            if int(it.get('origen_factura_id', 0) or 0) == rec_id:
                                existe = True
                                break
                        except Exception:
                            continue
                    if (not existe) or str(venta_meta.get('modo', '') or '').strip().upper() != 'CTACTE':
                        out['ventas_ctacte_faltantes'] += 1
                        if rec_id not in seen_venta:
                            out['fix_facturas_venta'].append(rec)
                            seen_venta.add(rec_id)
            else:
                out['ventas_caja_esperadas'] += 1
                if not bool(rec.get('impactar_caja', True)):
                    out['ventas_sin_impacto_manual'] += 1
                else:
                    ref = _venta_ref_factura(rec)
                    if (ref not in caja_refs) or str(venta_meta.get('modo', '') or '').strip().upper() != 'CAJA':
                        out['ventas_caja_faltantes'] += 1
                        if rec_id not in seen_venta:
                            out['fix_facturas_venta'].append(rec)
                            seen_venta.add(rec_id)

    for item in list((getattr(app, 'compras', {}) or {}).get('items', []) or []):
        if not isinstance(item, dict):
            continue
        out['compras_total'] += 1
        try:
            compra_id = int(item.get('id') or 0)
        except Exception:
            compra_id = 0
        if str(item.get('estado', '') or '').strip().upper() != 'COMPRADO':
            continue
        out['compras_compradas'] += 1
        if compra_id <= 0:
            continue
        if not _stock_origin_movimientos(app, 'COMPRA', compra_id):
            out['compras_stock_faltante'] += 1
            if compra_id not in seen_compra_stock:
                out['fix_compras_stock'].append(item)
                seen_compra_stock.add(compra_id)

        proveedor = _buscar_proveedor(app, prov_norm=str(item.get('prov_cuit', '') or ''), prov_nombre=str(item.get('proveedor', '') or ''))
        if not proveedor:
            out['compras_sin_proveedor'] += 1
            if len(out['warnings']) < 50:
                out['warnings'].append(f"Compra #{compra_id}: no se encontró proveedor para registrar deuda.")
            continue
        prov_norm = solo_digitos(proveedor.get('cuit', ''))
        if not prov_norm:
            out['compras_proveedor_sin_cuit'] += 1
            if len(out['warnings']) < 50:
                out['warnings'].append(f"Compra #{compra_id}: el proveedor no tiene CUIT.")
            continue
        ref = _compra_ref(item)
        obj = prov_data.get(prov_norm) or {}
        existe_doc = False
        for doc in list(obj.get('docs', []) or []):
            try:
                if str(doc.get('ref', '') or '').strip() == ref or int(doc.get('origen_compra_id', 0) or 0) == compra_id:
                    existe_doc = True
                    break
            except Exception:
                continue
        if not existe_doc:
            out['compras_proveedor_faltante'] += 1
            if compra_id not in seen_compra_prov:
                out['fix_compras_proveedor'].append(item)
                seen_compra_prov.add(compra_id)
    return out



def svc_cierre_comercial(app, *, aplicar_fix: bool = False) -> dict[str, Any]:
    snapshots = {}
    if aplicar_fix:
        for attr_name in ('facturas', 'stock_movimientos', 'productos', 'resumenes', 'caja', 'compras', 'provdb'):
            snapshots[attr_name] = _snapshot_attr(app, attr_name)

    scan_before = _cierre_comercial_scan(app)
    cambios: list[str] = []
    warnings: list[str] = list(scan_before.get('warnings') or [])
    changed: set[str] = set()
    reparados = {
        'ventas_caja': 0,
        'ventas_ctacte': 0,
        'facturas_stock': 0,
        'movimientos_stock': 0,
        'facturas_costos': 0,
        'compras_stock': 0,
        'compras_proveedor': 0,
    }

    if aplicar_fix:
        try:
            for rec in list(scan_before.get('fix_facturas_stock') or []):
                data = {
                    'tipo': str(rec.get('tipo', '') or ''),
                    'fecha': str(rec.get('fecha', '') or ''),
                    'items': copy.deepcopy(list(rec.get('items') or [])),
                }
                result = _stock_sync_factura_record(app, rec, data)
                added = len(result.get('applied') or [])
                if added > 0 or isinstance(rec.get('stock'), dict):
                    changed.update({'facturas', 'stock_movimientos', 'productos'})
                if added > 0:
                    reparados['facturas_stock'] += 1
                    reparados['movimientos_stock'] += added
                    if len(cambios) < 50:
                        cambios.append(f"Factura ID {int(rec.get('id') or 0)}: se regeneraron {added} movimiento(s) de stock.")
                warnings.extend(list(result.get('warnings') or []))

            for rec in list(scan_before.get('fix_facturas_costos') or []):
                _factura_costear_items(app, rec, rec)
                changed.add('facturas')
                reparados['facturas_costos'] += 1
                if len(cambios) < 50:
                    cambios.append(f"Factura ID {int(rec.get('id') or 0)}: se recalcularon costos y márgenes.")

            for rec in list(scan_before.get('fix_facturas_venta') or []):
                cuit_norm = solo_digitos(str(rec.get('cuit', '') or (rec.get('cliente_snapshot', {}) or {}).get('cuit', '')))
                cli = _buscar_cliente(app, cuit_norm) or copy.deepcopy(rec.get('cliente_snapshot') or {})
                rentabilidad = rec.get('costos') if isinstance(rec.get('costos'), dict) else {}
                if not rentabilidad:
                    rentabilidad = _factura_costear_items(app, rec, rec)
                    changed.add('facturas')
                result = _venta_integrar_caja_ctacte(app, cli=cli, rec=rec, rentabilidad=rentabilidad)
                changed.add('facturas')
                if result.get('caja_applied'):
                    changed.add('caja')
                    reparados['ventas_caja'] += 1
                    if len(cambios) < 50:
                        cambios.append(f"Factura ID {int(rec.get('id') or 0)}: se normalizó impacto en caja.")
                if result.get('ctacte_applied'):
                    changed.add('resumenes')
                    reparados['ventas_ctacte'] += 1
                    if len(cambios) < 50:
                        cambios.append(f"Factura ID {int(rec.get('id') or 0)}: se normalizó impacto en cuenta corriente.")
                warnings.extend(list(result.get('warnings') or []))

            for item in list(scan_before.get('fix_compras_stock') or []):
                result = _stock_sync_compra_items(app, [item])
                added = len(result.get('applied') or [])
                if added > 0:
                    changed.update({'compras', 'stock_movimientos', 'productos'})
                    reparados['compras_stock'] += 1
                    if len(cambios) < 50:
                        cambios.append(f"Compra #{int(item.get('id') or 0)}: se regeneró impacto de stock.")
                warnings.extend(list(result.get('warnings') or []))

            for item in list(scan_before.get('fix_compras_proveedor') or []):
                result = _compra_sync_proveedor_docs(app, [item])
                added = len(result.get('applied') or [])
                if added > 0:
                    changed.update({'compras', 'proveedores'})
                    reparados['compras_proveedor'] += 1
                    if len(cambios) < 50:
                        cambios.append(f"Compra #{int(item.get('id') or 0)}: se regeneró comprobante automático en proveedor.")
                warnings.extend(list(result.get('warnings') or []))

            if changed.intersection({'stock_movimientos', 'productos', 'compras'}):
                _costos_recalcular_desde_historial(app)
                changed.add('productos')

            payloads: dict[str, Any] = {}
            if 'facturas' in changed:
                payloads['facturas'] = app.facturas
            if 'stock_movimientos' in changed:
                payloads['stock_movimientos'] = app.stock_movimientos
            if 'productos' in changed:
                payloads['productos'] = app.productos
            if 'resumenes' in changed:
                payloads['resumenes'] = app.resumenes
            if 'caja' in changed:
                payloads['caja'] = app.caja
            if 'compras' in changed:
                payloads['compras'] = app.compras
            if 'proveedores' in changed:
                app.provdb.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
                payloads['proveedores'] = app.provdb
            if payloads:
                _persist_payloads(app, payloads)
                _refresh_ui_domains(app, 'facturacion', 'compras', 'productos', 'proveedores', 'caja')
        except Exception:
            _restore_attrs(app, snapshots)
            raise

    scan_after = _cierre_comercial_scan(app)
    valorizacion = productos_resumen_valorizacion(app)
    warnings = [str(x) for x in warnings if str(x or '').strip()]
    dedup: list[str] = []
    seen_warn: set[str] = set()
    for txt in warnings:
        if txt in seen_warn:
            continue
        seen_warn.add(txt)
        dedup.append(txt)
    warnings = dedup[:50]
    ok = (
        int(scan_after.get('ventas_caja_faltantes', 0) or 0) == 0
        and int(scan_after.get('ventas_ctacte_faltantes', 0) or 0) == 0
        and int(scan_after.get('facturas_stock_faltantes', 0) or 0) == 0
        and int(scan_after.get('facturas_costos_faltantes', 0) or 0) == 0
        and int(scan_after.get('compras_stock_faltante', 0) or 0) == 0
        and int(scan_after.get('compras_proveedor_faltante', 0) or 0) == 0
        and int(scan_after.get('ventas_ctacte_sin_cuit', 0) or 0) == 0
        and int(scan_after.get('compras_sin_proveedor', 0) or 0) == 0
        and int(scan_after.get('compras_proveedor_sin_cuit', 0) or 0) == 0
    )
    return {
        'ok': ok,
        'antes': scan_before,
        'despues': scan_after,
        'reparados': reparados,
        'cambios': cambios[:50],
        'warnings': warnings,
        'persistido': bool(changed) if aplicar_fix else False,
        'productos_total': len(list((getattr(app, 'productos', {}) or {}).get('items', []) or [])),
        'stock_total': safe_float(valorizacion.get('total_stock', 0)),
        'stock_valorizado_total': safe_float(valorizacion.get('total_inmovilizado', 0)),
        'margen_stock_estimado_total': safe_float(valorizacion.get('total_margen_estimado_stock', 0)),
    }


def _cheque_tercero_debe_impactar_proveedor(row: dict | None) -> bool:
    row = row or {}
    estado = (str(row.get('ESTADO', '')) or '').strip().upper()
    prov_norm = solo_digitos(str(row.get('CUIT PROVEEDOR', '')))
    prov_nombre = str(row.get('PROVEEDOR', '') or row.get('CEDIDO A', '') or '').strip()
    return estado == 'CEDIDO A' and bool(prov_norm or prov_nombre)


def _build_proveedor_pago_desde_cheque_tercero(row: dict | None, *, pago_id: int) -> dict[str, Any]:
    row = row or {}
    num_raw = str(row.get('NUMERO CHEQUE', '') or '').strip()
    num = solo_digitos(num_raw) or num_raw
    banco = str(row.get('BANCO', '') or '').strip()
    tipo = (str(row.get('TIPO', 'CHEQUE')) or 'CHEQUE').strip().upper()
    fecha = str(row.get('FECHA CEDIDO', '') or '').strip() or hoy_str()
    fvto = str(row.get('FECHA VENCIMIENTO', '') or '').strip()
    monto = float(safe_float(row.get('MONTO', 0.0)))
    ref = f'CHT:{num}:{banco}'
    detalle = f'Cheque terceros {tipo} N° {num}'
    if banco:
        detalle += f' {banco}'
    if fvto:
        detalle += f' Vto {fvto}'
    return {
        'id': int(pago_id or 0),
        'fecha': fecha,
        'forma': 'Cheque terceros',
        'monto': monto,
        'detalle': detalle,
        'ref': ref,
        'cheque_rownum': int(row.get('_ROW', 0) or 0),
        'cheque_uid': _normalize_cheque_uid(row.get(CHEQUE_UID_FIELD) or row.get('cheque_uid')),
        'cheque_numero': str(num or '').strip(),
        'cheque_banco': str(banco or '').strip(),
        'cheque_estado': str(row.get('ESTADO', '') or '').strip().upper(),
        'cheque_fecha_cedido': str(fecha or '').strip(),
        'cheque_proveedor': str(row.get('PROVEEDOR', '') or row.get('CEDIDO A', '') or '').strip(),
        'cheque_cuit_proveedor': solo_digitos(str(row.get('CUIT PROVEEDOR', '') or '')),
    }



def _append_proveedor_pago_desde_cheque_tercero(app, provdb_payload: dict[str, Any], row: dict | None) -> tuple[bool, str, dict[str, Any] | None]:
    row = row or {}
    proveedor = _buscar_proveedor(app, str(row.get('CUIT PROVEEDOR', '')), str(row.get('PROVEEDOR', '')))
    if not proveedor:
        return False, '', None
    prov_key = str(_prov_key_for_record(proveedor, ensure=True) or '').strip()
    if not prov_key:
        prov_key = solo_digitos(proveedor.get('cuit', '')) or str(proveedor.get('nombre', '') or '').strip()
    if not prov_key:
        return False, '', None

    monto = safe_float(row.get('MONTO', 0.0))
    if monto <= 0:
        return False, prov_key, None

    provdb_payload.setdefault('data', {})
    provdb_payload.setdefault('_meta', {})
    provdb_payload['_meta'].setdefault('next_pago', 1)
    provdb_payload.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
    provdb_payload['data'].setdefault(prov_key, {'docs': [], 'pagos': []})
    objp = provdb_payload['data'][prov_key]
    objp.setdefault('pagos', [])

    next_pago = int(provdb_payload['_meta'].get('next_pago', 1) or 1)
    pago = _build_proveedor_pago_desde_cheque_tercero(row, pago_id=next_pago)
    ref = str(pago.get('ref', '') or '').strip()
    monto_pago = float(safe_float(pago.get('monto', 0.0)))
    for existente in list(objp.get('pagos', []) or []):
        if str(existente.get('ref', '') or '').strip() != ref:
            continue
        if abs(float(safe_float(existente.get('monto', 0.0))) - monto_pago) > 0.05:
            continue
        return False, prov_key, dict(existente)

    provdb_payload['_meta']['next_pago'] = next_pago + 1
    objp['pagos'].append(pago)
    return True, prov_key, pago



def _aplicar_proveedor_por_cheque_tercero(app, row: dict | None) -> tuple[bool, str]:
    provdb = getattr(app, 'provdb', None)
    if not isinstance(provdb, dict):
        provdb = {'_meta': {'next_doc': 1, 'next_pago': 1}, 'proveedores': list(getattr(app, 'proveedores', []) or []), 'data': {}}
        app.provdb = provdb
    changed, prov_norm, _pago = _append_proveedor_pago_desde_cheque_tercero(app, provdb, row)
    return changed, prov_norm


def _persist_proveedores_state(app) -> None:
    payload = copy.deepcopy(getattr(app, 'provdb', {}) or {})
    payload.setdefault('_meta', {}).setdefault('next_doc', 1)
    payload.setdefault('_meta', {}).setdefault('next_pago', 1)
    payload.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
    payload.setdefault('data', {})
    if hasattr(app, '_repo_save_proveedores'):
        app._repo_save_proveedores(payload)
        app.provdb = payload
    elif hasattr(app, '_save_proveedores'):
        app.provdb = payload
        app._save_proveedores()
    else:
        raise AttributeError('No existe persistencia para proveedores')


def _sincronizar_proveedor_por_cheque_tercero(app, original_row: dict | None, updated_row: dict | None) -> bool:
    original_row = original_row or {}
    updated_row = updated_row or {}
    prov_snapshot = copy.deepcopy(getattr(app, 'provdb', {}))
    changed = False
    refresh_prov = ''
    try:
        if _cheque_tercero_debe_impactar_proveedor(original_row) and hasattr(app, '_revertir_proveedor_por_cheque'):
            changed = bool(app._revertir_proveedor_por_cheque(
                solo_digitos(str(original_row.get('CUIT PROVEEDOR', ''))),
                str(original_row.get('PROVEEDOR', '') or ''),
                str(original_row.get('NUMERO CHEQUE', '') or ''),
                str(original_row.get('BANCO', '') or ''),
                safe_float(original_row.get('MONTO', 0.0)),
            )) or changed
            refresh_prov = refresh_prov or solo_digitos(str(original_row.get('CUIT PROVEEDOR', '')))

        if _cheque_tercero_debe_impactar_proveedor(updated_row):
            ok, prov_norm = _aplicar_proveedor_por_cheque_tercero(app, updated_row)
            changed = ok or changed
            refresh_prov = refresh_prov or prov_norm

        if changed:
            _persist_proveedores_state(app)
            _refresh_proveedores_ui(app, refresh_prov)
        return changed
    except Exception:
        try:
            app.provdb = prov_snapshot
        except Exception:
            pass
        raise


def _sincronizar_cliente_por_cheque_tercero(app, original_row: dict | None, updated_row: dict | None) -> dict[str, Any]:
    original_row = original_row or {}
    updated_row = updated_row or {}
    relevant_before = (
        solo_digitos(str(original_row.get('NUMERO CHEQUE', ''))),
        str(original_row.get('BANCO', '') or '').strip().lower(),
        str(original_row.get('FECHA EMISION', '') or '').strip(),
        str(original_row.get('FECHA VENCIMIENTO', '') or '').strip(),
        round(float(safe_float(original_row.get('MONTO', 0.0))), 2),
        solo_digitos(str(original_row.get('CUIT', ''))),
    )
    relevant_after = (
        solo_digitos(str(updated_row.get('NUMERO CHEQUE', ''))),
        str(updated_row.get('BANCO', '') or '').strip().lower(),
        str(updated_row.get('FECHA EMISION', '') or '').strip(),
        str(updated_row.get('FECHA VENCIMIENTO', '') or '').strip(),
        round(float(safe_float(updated_row.get('MONTO', 0.0))), 2),
        solo_digitos(str(updated_row.get('CUIT', ''))),
    )
    if relevant_before == relevant_after:
        return {'changed': False, 'recibos': []}

    cuit_norm = solo_digitos(str(updated_row.get('CUIT', '')) or str(original_row.get('CUIT', '')) )
    if not cuit_norm:
        return {'changed': False, 'recibos': []}

    cliente = _buscar_cliente(app, cuit_norm)
    if not cliente:
        return {'changed': False, 'recibos': []}

    lista = app._rec_list(cuit_norm)
    if not lista:
        return {'changed': False, 'recibos': []}

    snapshots = _snapshot_domain_state(app, sel_norm=cuit_norm, recibos=True, resumenes=True, caja=False)
    changed_recibos = []
    deleted_pdfs = []
    delta_recibos_directos = 0.0
    rebuild_stmt_nums: list[int] = []
    try:
        for recibo in lista:
            changed_here = False
            old_total = float(recibo.get('monto_total', 0.0) or 0.0)
            for item in list(recibo.get('items', []) or []):
                if not _recibo_item_matches_cheque_row(item, original_row):
                    continue
                item['cheque_numero'] = str(updated_row.get('NUMERO CHEQUE', '') or item.get('cheque_numero', '') or '').strip()
                item['cheque_banco'] = str(updated_row.get('BANCO', '') or item.get('cheque_banco', '') or '').strip()
                item['cheque_emision'] = str(updated_row.get('FECHA EMISION', '') or item.get('cheque_emision', '') or '').strip()
                item['cheque_vencimiento'] = str(updated_row.get('FECHA VENCIMIENTO', '') or item.get('cheque_vencimiento', '') or '').strip()
                item['monto'] = float(safe_float(updated_row.get('MONTO', item.get('monto', 0.0))))
                changed_here = True

            if not changed_here:
                continue

            recibo['monto_total'] = float(sum(float(it.get('monto', 0.0) or 0.0) for it in (recibo.get('items', []) or [])))
            delta = float(recibo.get('monto_total', 0.0) or 0.0) - float(old_total)

            applied_stmt = recibo.get('applied_stmt')
            if applied_stmt == 'RECIBO':
                delta_recibos_directos += float(delta)
            else:
                try:
                    stmt_num = int(applied_stmt or 0)
                except Exception:
                    stmt_num = 0
                if stmt_num > 0:
                    rebuild_stmt_nums.append(stmt_num)

            old_pdf = str(recibo.get('pdf_path', '') or '')
            ruta_nueva = app._generar_pdf_recibo(cliente, recibo)
            recibo['pdf_path'] = ruta_nueva
            if old_pdf and old_pdf != ruta_nueva:
                deleted_pdfs.append(old_pdf)

            changed_recibos.append(int(recibo.get('numero', 0) or 0))

        if not changed_recibos:
            return {'changed': False, 'recibos': []}

        obj = app._res_get_obj(cuit_norm)
        if abs(float(delta_recibos_directos)) > 0.0001:
            obj['saldo_base'] = float(obj.get('saldo_base', 0.0) or 0.0) - float(delta_recibos_directos)
        rebuilt = _resumen_rebuild_for_receipt_change(app, sel_norm=cuit_norm, stmt_nums=rebuild_stmt_nums)
        payloads = {
            'recibos': _collection_payload_for_persist(app, 'recibos', cuit_norm),
            'resumenes': _collection_payload_for_persist(app, 'resumenes', cuit_norm),
        }
        _persist_payloads(app, payloads)
    except Exception:
        _restore_after_service_error(app, snapshots)
        raise

    for path in deleted_pdfs:
        try:
            app._safe_delete_file(path)
        except Exception:
            pass

    try:
        if hasattr(app, '_rec_cargar_historial'):
            app._rec_cargar_historial()
    except Exception:
        pass
    try:
        if _stable_client_key(getattr(app, 'res_sel_norm', '') or '') == _stable_client_key(cuit_norm) and hasattr(app, '_res_refresh_all'):
            app._res_refresh_all()
    except Exception:
        pass
    return {
        'changed': True,
        'recibos': changed_recibos,
        'delta': float(delta_recibos_directos),
        'rebuild_stmts': sorted({int(n) for n in rebuild_stmt_nums if int(n) > 0}),
        'rebuild_applied': bool(rebuilt),
    }


def _sumar_efectivo_recibo(recibo: dict) -> float:
    total = 0.0
    for it in (recibo or {}).get('items', []) or []:
        try:
            if str(it.get('forma_pago', '')).strip().lower() == 'efectivo':
                total += float(it.get('monto', 0.0) or 0.0)
        except Exception:
            continue
    return float(total)


def _caja_add_mov_in_memory(app, *, descripcion: str, debe: float = 0.0, haber: float = 0.0, fecha: str | None = None, ref: str = '') -> int:
    caja = app.caja
    if fecha is None:
        fecha = hoy_str()
    caja.setdefault('_meta', {}).setdefault('next_id', 1)
    mid = int(caja['_meta']['next_id'])
    caja['_meta']['next_id'] = mid + 1
    caja.setdefault('movs', []).append({
        'id': mid,
        'fecha': fecha,
        'descripcion': str(descripcion or '').strip(),
        'debe': float(debe or 0.0),
        'haber': float(haber or 0.0),
        'ref': ref,
    })
    return mid


def _caja_remove_mov_in_memory(app, mov_id: int | None = None, *, ref: str = '', fecha: str = '', haber: float | None = None, debe: float | None = None, desc_prefix: str = '') -> bool:
    caja = app.caja
    movs = list(caja.get('movs', []) or [])
    if mov_id is not None:
        out = []
        removed = False
        for m in movs:
            try:
                if int(m.get('id', -1)) == int(mov_id):
                    removed = True
                    continue
            except Exception:
                pass
            out.append(m)
        caja['movs'] = out
        return removed

    out = []
    removed = False
    for m in movs:
        if removed:
            out.append(m)
            continue
        ok = True
        if ref and str(m.get('ref', '')) != ref:
            ok = False
        if fecha and str(m.get('fecha', '')) != fecha:
            ok = False
        if haber is not None and abs(float(m.get('haber', 0.0) or 0.0) - float(haber)) > 0.0001:
            ok = False
        if debe is not None and abs(float(m.get('debe', 0.0) or 0.0) - float(debe)) > 0.0001:
            ok = False
        if desc_prefix and not str(m.get('descripcion', '')).startswith(desc_prefix):
            ok = False
        if ok:
            removed = True
            continue
        out.append(m)
    caja['movs'] = out
    return removed


def _caja_desaplicar_recibo_in_memory(app, sel_norm: str, recibo: dict, cliente: dict | None = None) -> float:
    efectivo = _sumar_efectivo_recibo(recibo)
    if efectivo <= 0:
        return 0.0
    try:
        recibo_num = int((recibo or {}).get('numero', 0) or 0)
    except Exception:
        recibo_num = 0
    mov_id = (recibo or {}).get('caja_mov_id', None)
    ref_caja = str((recibo or {}).get('caja_ref') or (recibo or {}).get('ref') or f'RECIBO:{sel_norm}:{recibo_num}').strip()
    if mov_id not in (None, '', 0, '0'):
        try:
            _caja_remove_mov_in_memory(app, int(mov_id))
        except Exception:
            _caja_remove_mov_in_memory(app, mov_id=mov_id)
    if ref_caja:
        _caja_remove_mov_in_memory(app, ref=ref_caja)
    if cliente is not None:
        desc_prefix = f"PAGO DE {cliente.get('nombre', '')}".strip()
        _caja_remove_mov_in_memory(app, ref='', fecha=str((recibo or {}).get('fecha', '') or ''), debe=float(efectivo), desc_prefix=desc_prefix)
    try:
        recibo.pop('caja_mov_id', None)
    except Exception:
        pass
    try:
        recibo.pop('caja_ref', None)
    except Exception:
        pass
    return float(efectivo)


def _caja_aplicar_recibo_in_memory(app, sel_norm: str, recibo: dict, cliente: dict | None = None) -> float:
    efectivo = _sumar_efectivo_recibo(recibo)
    if efectivo <= 0 or not cliente:
        try:
            recibo.pop('caja_mov_id', None)
        except Exception:
            pass
        try:
            recibo.pop('caja_ref', None)
        except Exception:
            pass
        return 0.0
    try:
        recibo_num = int((recibo or {}).get('numero', 0) or 0)
    except Exception:
        recibo_num = 0
    ref_caja = str((recibo or {}).get('ref') or f'RECIBO:{sel_norm}:{recibo_num}').strip()
    mov_id = _caja_add_mov_in_memory(
        app,
        descripcion=f"PAGO DE {cliente.get('nombre', '')}",
        debe=float(efectivo),
        haber=0.0,
        fecha=(recibo or {}).get('fecha', hoy_str()),
        ref=ref_caja,
    )
    try:
        recibo['caja_mov_id'] = int(mov_id)
    except Exception:
        recibo['caja_mov_id'] = mov_id
    recibo['caja_ref'] = ref_caja
    return float(efectivo)


def _marcar_docs_vinculados_in_memory(app, cuit_norm: str, recibo_num: int, seleccion: list, monto_total: float | None = None, fecha: str | None = None):
    """Aplica el recibo a los ítems seleccionados.

    Antes se marcaba el ítem completo como pagado aunque el recibo fuera parcial.
    Ahora se imputa el monto real del recibo, dejando saldo pendiente si corresponde.
    """
    cuit_norm = _stable_client_key(cuit_norm)
    if not cuit_norm or not seleccion:
        return False
    try:
        obj = app._res_get_obj(cuit_norm)
    except Exception:
        return False
    try:
        restante = None if monto_total is None else round(float(monto_total or 0.0), 2)
    except Exception:
        restante = None
    changed = False
    refs = _recibo_selected_item_refs(app, cuit_norm, seleccion, only_open=None)
    for _idx, it in refs:
        try:
            total_it = _recibo_item_total_bruto(obj, it)
            pagado_antes = _recibo_item_pagado_monto(it)
            pendiente = round(max(0.0, float(total_it) - float(pagado_antes)), 2)
            if pendiente <= 0.01:
                continue
            if restante is None:
                aplicar = pendiente
            else:
                if restante <= 0.01:
                    break
                aplicar = min(float(restante), float(pendiente))
            aplicar = round(float(aplicar), 2)
            if aplicar <= 0.0:
                continue
            pagos = list(it.get('pagos_recibos') or [])
            pagos.append({'recibo': int(recibo_num), 'monto': aplicar, 'fecha': fecha or hoy_str()})
            it['pagos_recibos'] = pagos
            pagado_despues = round(float(pagado_antes) + float(aplicar), 2)
            it['monto_pagado'] = min(float(total_it), pagado_despues)
            if pagado_despues + 0.01 >= float(total_it):
                it['paid'] = True
                it['linked_recibo'] = int(recibo_num)
                it['paid_by'] = f'RECIBO:{int(recibo_num)}'
            else:
                # Parcial: no se bloquea el ítem para que pueda volver a cobrarse el saldo.
                it['paid'] = False
                if int(it.get('linked_recibo') or 0) == int(recibo_num):
                    it['linked_recibo'] = None
                it['paid_by'] = 'RECIBO_PARCIAL'
            changed = True
            if restante is not None:
                restante = round(float(restante) - float(aplicar), 2)
        except Exception:
            continue
    if changed:
        try:
            app._res_actualizar_stmts_pagados(cuit_norm, fecha=fecha)
        except Exception:
            pass
    return changed


def _desvincular_docs_por_recibo_in_memory(app, cuit_norm: str, recibo_num: int):
    cuit_norm = _stable_client_key(cuit_norm)
    if not cuit_norm:
        return False
    try:
        obj = app._res_get_obj(cuit_norm)
    except Exception:
        return False
    items = obj.get('items', []) if isinstance(obj, dict) else []
    changed = False
    for it in items:
        try:
            pagos = list(it.get('pagos_recibos') or [])
            nuevos = []
            removed = False
            for p in pagos:
                try:
                    if int((p or {}).get('recibo') or (p or {}).get('numero') or 0) == int(recibo_num):
                        removed = True
                        continue
                except Exception:
                    pass
                nuevos.append(p)
            if removed:
                it['pagos_recibos'] = nuevos
                it['monto_pagado'] = _recibo_item_pagado_monto(it)
                changed = True
            if int(it.get('linked_recibo') or 0) == int(recibo_num):
                it['linked_recibo'] = None
                changed = True
            if str(it.get('paid_by', '')).strip().upper() == f'RECIBO:{int(recibo_num)}' or str(it.get('paid_by', '')).strip().upper() == 'RECIBO_PARCIAL':
                if _recibo_item_pendiente_monto(obj, it) > 0.01:
                    it['paid'] = False
                    if not nuevos:
                        it['paid_by'] = None
                    else:
                        it['paid_by'] = 'RECIBO_PARCIAL'
                else:
                    it['paid'] = True
                    if nuevos:
                        try:
                            it['linked_recibo'] = int((nuevos[-1] or {}).get('recibo') or 0) or None
                            it['paid_by'] = f"RECIBO:{int(it['linked_recibo'])}" if it.get('linked_recibo') else 'RECIBO'
                        except Exception:
                            it['paid_by'] = 'RECIBO'
                changed = True
        except Exception:
            continue
    if changed:
        try:
            app._res_actualizar_stmts_pagados(cuit_norm, fecha=None)
        except Exception:
            pass
    return changed



# V120PG4: impacto correcto de recibos aplicados a ítems todavía no cerrados en resumen.
# Si un recibo se aplica a ítems abiertos del Resumen de Cuenta, esos ítems se marcan como pagados
# y dejan de sumar en el período actual. Por eso NO debe descontarse además esa misma parte de
# saldo_base, porque se genera saldo a favor falso (caso detectado con Transferencia).
def _recibo_total_items_abiertos_seleccionados(app, cuit_norm: str, seleccion: list | None) -> float:
    cuit_norm = _stable_client_key(cuit_norm)
    if not cuit_norm or not seleccion:
        return 0.0
    try:
        obj = app._res_get_obj(cuit_norm)
    except Exception:
        return 0.0
    total = 0.0
    for _idx, it in _recibo_selected_item_refs(app, cuit_norm, seleccion, only_open=True):
        try:
            total += _recibo_item_pendiente_monto(obj, it)
        except Exception:
            continue
    return round(float(total), 2)


def _recibo_calcular_impacto_saldo_base(app, cuit_norm: str, monto_total: float, seleccion: list | None) -> tuple[float, float]:
    """Devuelve (impacto_saldo_base, total_items_abiertos_seleccionados)."""
    try:
        monto_total = round(float(monto_total or 0.0), 2)
    except Exception:
        monto_total = 0.0
    total_abiertos = _recibo_total_items_abiertos_seleccionados(app, cuit_norm, seleccion)
    # La parte aplicada a ítems abiertos ya se descuenta al marcarlos pagados.
    # Solo el resto del recibo debe descontar saldo anterior/saldo_base.
    impacto = round(max(0.0, float(monto_total) - float(total_abiertos)), 2)
    return impacto, total_abiertos

def _cheque_rows_from_recibo(recibo: dict, cliente: dict | None) -> list[dict]:
    out = []
    cliente = cliente or {}
    for it in (recibo or {}).get('items', []) or []:
        try:
            if not es_forma_cheque(str(it.get('forma_pago', ''))):
                continue
            out.append({
                'tipo': str(it.get('forma_pago', 'Cheque')).strip().upper(),
                'fecha_entregado': (it.get('fecha', '') or (recibo or {}).get('fecha', hoy_str())),
                'numero': it.get('cheque_numero', ''),
                'banco': it.get('cheque_banco', ''),
                'emision': it.get('cheque_emision', ''),
                'vencimiento': it.get('cheque_vencimiento', ''),
                'monto': float(it.get('monto', 0.0) or 0.0),
                'cliente': cliente.get('nombre', ''),
                'cuit': cliente.get('cuit', ''),
                'ref': (recibo or {}).get('ref', ''),
            })
        except Exception:
            continue
    return out


def svc_recibo_guardar(app, *, sel_norm: str, cliente: dict, pagos_actuales: list[dict], fecha: str, observaciones: str, aplicado_a: list | None = None) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    cliente = cliente or _buscar_cliente(app, sel_norm)
    # Para clientes sin CUIT, trabajar siempre con la clave interna estable (_uid).
    # Si el recibo llega con una clave vieja/de pantalla, migramos recibos/resúmenes/facturas al UID.
    canonical_key = _canonical_client_key(app, sel_norm, cliente)
    if canonical_key and canonical_key != sel_norm:
        _migrate_cliente_key_in_memory(app, sel_norm, canonical_key)
        sel_norm = canonical_key
    pagos_actuales = copy.deepcopy(list(pagos_actuales or []))
    aplicado_a = copy.deepcopy(list(aplicado_a or []))
    if not sel_norm or not cliente:
        raise ValueError('Cliente inválido para guardar recibo.')
    if not pagos_actuales:
        raise ValueError('No hay pagos cargados.')

    monto_total = float(sum(float(p.get('monto', 0.0) or 0.0) for p in pagos_actuales))
    saldo_base_impacto, total_items_abiertos_aplicados = _recibo_calcular_impacto_saldo_base(app, sel_norm, monto_total, aplicado_a)
    efectivo_total = float(sum(
        float(p.get('monto', 0.0) or 0.0)
        for p in pagos_actuales
        if str(p.get('forma_pago', '')).strip().lower() == 'efectivo'
    ))
    usa_caja = bool(efectivo_total > 0.0)

    snapshots = {} if _is_postgres_mode(app) else _snapshot_domain_state(app, sel_norm=sel_norm, recibos=True, resumenes=True, caja=usa_caja)
    _svc_trace(app, 'guardar_recibo', 'inicio', detalle=f'cliente={sel_norm} | pagos={len(pagos_actuales)} | usa_caja={int(usa_caja)} | snapshots={0 if not snapshots else len(snapshots)}')
    num = int(app.recibos.get('_meta', {}).get('next_num', 1) or 1)
    recibo = {
        'numero': num,
        'ref': f'RECIBO:{sel_norm}:{num}',
        'fecha': (str(fecha or '').strip() or hoy_str()),
        'items': pagos_actuales,
        'monto_total': monto_total,
        'pdf_path': '',
        'observaciones': str(observaciones or '').strip(),
        'applied_stmt': 'RECIBO',
        'aplicado_a': aplicado_a,
        # V120PG4: guarda cuánto de este recibo impactó realmente en saldo_base.
        # Si se aplicó a ítems abiertos, esa parte no se descuenta dos veces.
        'saldo_base_impacto': float(saldo_base_impacto),
        'total_items_abiertos_aplicados': float(total_items_abiertos_aplicados),
    }

    _svc_trace(app, 'guardar_recibo', 'antes_pdf', detalle=f'numero={num}')
    ruta_pdf = app._generar_pdf_recibo(cliente, recibo)
    _svc_trace(app, 'guardar_recibo', 'despues_pdf', detalle=str(ruta_pdf))
    recibo['pdf_path'] = ruta_pdf

    try:
        _svc_trace(app, 'guardar_recibo', 'antes_mutacion_memoria')
        app.recibos.setdefault('_meta', {}).setdefault('next_num', 1)
        app.recibos['_meta']['next_num'] = num + 1
        app._rec_list(sel_norm).append(recibo)
        _marcar_docs_vinculados_in_memory(app, sel_norm, num, aplicado_a, monto_total=monto_total, fecha=recibo.get('fecha', hoy_str()))
        obj = app._res_get_obj(sel_norm)
        obj['saldo_base'] = float(obj.get('saldo_base', 0.0)) - float(saldo_base_impacto)
        if usa_caja:
            _caja_aplicar_recibo_in_memory(app, sel_norm, recibo, cliente)
        try:
            app._res_actualizar_stmts_pagados(sel_norm, fecha=recibo.get('fecha', hoy_str()))
        except Exception:
            pass
        payloads = {
            'recibos': _collection_payload_for_persist(app, 'recibos', sel_norm),
            'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm),
        }
        if usa_caja:
            payloads['caja'] = app.caja
        _svc_trace(app, 'guardar_recibo', 'antes_persistir', detalle=','.join(sorted(payloads.keys())))
        _persist_payloads(app, payloads)
        _svc_trace(app, 'guardar_recibo', 'despues_persistir', detalle=','.join(sorted(payloads.keys())))
    except Exception:
        _svc_trace(app, 'guardar_recibo', 'error_en_servicio')
        _restore_after_service_error(app, snapshots)
        try:
            app._safe_delete_file(ruta_pdf)
        except Exception:
            pass
        raise

    _svc_trace(app, 'guardar_recibo', 'persistido_ok', detalle=f'numero={num}')
    warnings = []
    cheque_rows = _cheque_rows_from_recibo(recibo, cliente)
    if cheque_rows:
        try:
            _svc_trace(app, 'guardar_recibo', 'antes_cheques_excel', detalle=f'rows={len(cheque_rows)}')
            app._append_cheques_excel(cheque_rows)
            _svc_trace(app, 'guardar_recibo', 'despues_cheques_excel', detalle=f'rows={len(cheque_rows)}')
        except Exception as exc:
            warnings.append(f'No se pudo guardar el cheque en CHEQUES.xlsx: {exc}')

    try:
        _touch_operational_sync(app, 'recibos', f'guardar numero={num}')
    except Exception:
        pass
    _svc_trace(app, 'guardar_recibo', 'fin_ok', detalle=f'numero={num} | warnings={len(warnings)}')
    return {'recibo': recibo, 'ruta_pdf': ruta_pdf, 'warnings': warnings, 'cliente_key': sel_norm}


def svc_recibo_eliminar(app, *, sel_norm: str, recibo_nums: list[int]) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    nums_set = {int(n) for n in (recibo_nums or []) if str(n).strip()}
    if not sel_norm or not nums_set:
        return {'deleted': 0, 'found': 0}

    lista = app._rec_list(sel_norm)
    to_delete = []
    for r in list(lista):
        try:
            if int(r.get('numero', 0) or 0) in nums_set:
                to_delete.append(r)
        except Exception:
            continue
    if not to_delete:
        return {'deleted': 0, 'found': 0}

    usa_caja = any(_sumar_efectivo_recibo(r) > 0.0 for r in to_delete)
    snapshots = _snapshot_domain_state(app, sel_norm=sel_norm, recibos=True, resumenes=True, caja=usa_caja)
    cliente = _buscar_cliente(app, sel_norm)
    canonical_key = _canonical_client_key(app, sel_norm, cliente)
    if canonical_key and canonical_key != sel_norm:
        _migrate_cliente_key_in_memory(app, sel_norm, canonical_key)
        sel_norm = canonical_key
        lista = app._rec_list(sel_norm)
    pdf_paths = []
    cheque_targets = []
    try:
        for r in to_delete:
            try:
                recibo_num = int(r.get('numero', 0) or 0)
            except Exception:
                recibo_num = 0
            if usa_caja:
                _caja_desaplicar_recibo_in_memory(app, sel_norm, r, cliente)
            _desvincular_docs_por_recibo_in_memory(app, sel_norm, recibo_num)
            try:
                if r.get('applied_stmt') == 'RECIBO':
                    obj = app._res_get_obj(sel_norm)
                    impacto = r.get('saldo_base_impacto', None)
                    if impacto in (None, ''):
                        impacto = r.get('monto_total', 0.0)
                    obj['saldo_base'] = float(obj.get('saldo_base', 0.0)) + float(impacto or 0.0)
            except Exception:
                pass
            pdf_paths.append(str(r.get('pdf_path', '') or ''))
            cheque_targets.append((recibo_num, copy.deepcopy(r)))
        lista[:] = [r for r in lista if int(r.get('numero', 0) or 0) not in nums_set]
        try:
            app._res_actualizar_stmts_pagados(sel_norm, fecha=None)
        except Exception:
            pass
        payloads = {
            'recibos': _collection_payload_for_persist(app, 'recibos', sel_norm),
            'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm),
        }
        if usa_caja:
            payloads['caja'] = app.caja
        _svc_trace(app, 'guardar_recibo', 'antes_persistir', detalle=','.join(sorted(payloads.keys())))
        _persist_payloads(app, payloads)
        _svc_trace(app, 'guardar_recibo', 'despues_persistir', detalle=','.join(sorted(payloads.keys())))
    except Exception:
        _svc_trace(app, 'guardar_recibo', 'error_en_servicio')
        _restore_after_service_error(app, snapshots)
        raise

    for path in pdf_paths:
        try:
            app._safe_delete_file(path)
        except Exception:
            pass
    for recibo_num, recibo in cheque_targets:
        try:
            app._cheques_eliminar_por_recibo(sel_norm, recibo_num, recibo)
        except Exception:
            pass
    try:
        _touch_operational_sync(app, 'recibos', f'eliminar cantidad={len(to_delete)}')
    except Exception:
        pass

    return {'deleted': len(to_delete), 'found': len(to_delete)}


def svc_recibo_editar(app, *, sel_norm: str, recibo_num: int, fecha: str, observaciones: str, items: list[dict]) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    recibo_num = int(recibo_num or 0)
    num = recibo_num
    cliente = _buscar_cliente(app, sel_norm)
    canonical_key = _canonical_client_key(app, sel_norm, cliente)
    if canonical_key and canonical_key != sel_norm:
        _migrate_cliente_key_in_memory(app, sel_norm, canonical_key)
        sel_norm = canonical_key
    if not sel_norm or not cliente:
        raise ValueError('Cliente inválido para editar recibo.')

    lista = app._rec_list(sel_norm)
    recibo = next((r for r in lista if int(r.get('numero', 0) or 0) == int(recibo_num)), None)
    if recibo is None:
        raise ValueError('No se encontró el recibo a editar.')

    old_efectivo = _sumar_efectivo_recibo(recibo)
    snapshots = _snapshot_domain_state(app, sel_norm=sel_norm, recibos=True, resumenes=True, caja=bool(old_efectivo > 0.0))
    old_pdf_path = str(recibo.get('pdf_path', '') or '')
    old_total = float(recibo.get('monto_total', 0.0) or 0.0)
    old_impacto = recibo.get('saldo_base_impacto', None)
    if old_impacto in (None, ''):
        old_impacto = old_total
    try:
        old_impacto = float(old_impacto or 0.0)
    except Exception:
        old_impacto = float(old_total)
    applied_flag = (recibo.get('applied_stmt') == 'RECIBO')
    old_recibo_snapshot = copy.deepcopy(recibo)

    work_recibo = copy.deepcopy(recibo)
    work_recibo['fecha'] = (str(fecha or '').strip() or work_recibo.get('fecha', '') or hoy_str())
    work_recibo['observaciones'] = str(observaciones or '').strip()
    work_recibo['items'] = copy.deepcopy(list(items or []))
    work_recibo['monto_total'] = float(sum(float(it.get('monto', 0.0) or 0.0) for it in work_recibo.get('items', [])))
    new_impacto, new_total_abiertos = _recibo_calcular_impacto_saldo_base(app, sel_norm, work_recibo['monto_total'], work_recibo.get('aplicado_a') or [])
    work_recibo['saldo_base_impacto'] = float(new_impacto)
    work_recibo['total_items_abiertos_aplicados'] = float(new_total_abiertos)
    new_efectivo = _sumar_efectivo_recibo(work_recibo)
    usa_caja = bool(old_efectivo > 0.0 or new_efectivo > 0.0)
    if usa_caja and 'caja' not in snapshots:
        snapshots['caja'] = copy.deepcopy(getattr(app, 'caja', {}))

    ruta_nueva = app._generar_pdf_recibo(cliente, work_recibo)
    work_recibo['pdf_path'] = ruta_nueva

    try:
        delta = float(work_recibo.get('saldo_base_impacto', work_recibo.get('monto_total', 0.0)) or 0.0) - float(old_impacto)
        try:
            stmt_num_edit = int(recibo.get('applied_stmt', 0) or 0)
        except Exception:
            stmt_num_edit = 0

        if usa_caja:
            _caja_desaplicar_recibo_in_memory(app, sel_norm, recibo, cliente)
        recibo.clear()
        recibo.update(work_recibo)
        if applied_flag:
            obj = app._res_get_obj(sel_norm)
            obj['saldo_base'] = float(obj.get('saldo_base', 0.0)) - float(delta)
        elif stmt_num_edit > 0:
            _resumen_rebuild_for_receipt_change(app, sel_norm=sel_norm, stmt_nums=[stmt_num_edit])
        if usa_caja:
            _caja_aplicar_recibo_in_memory(app, sel_norm, recibo, cliente)
        payloads = {
            'recibos': _collection_payload_for_persist(app, 'recibos', sel_norm),
            'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm),
        }
        if usa_caja:
            payloads['caja'] = app.caja
        _svc_trace(app, 'guardar_recibo', 'antes_persistir', detalle=','.join(sorted(payloads.keys())))
        _persist_payloads(app, payloads)
        _svc_trace(app, 'guardar_recibo', 'despues_persistir', detalle=','.join(sorted(payloads.keys())))
    except Exception:
        _svc_trace(app, 'guardar_recibo', 'error_en_servicio')
        _restore_after_service_error(app, snapshots)
        try:
            app._safe_delete_file(ruta_nueva)
        except Exception:
            pass
        raise

    if old_pdf_path and old_pdf_path != ruta_nueva:
        try:
            app._safe_delete_file(old_pdf_path)
        except Exception:
            pass

    _svc_trace(app, 'editar_recibo', 'persistido_ok', detalle=f'numero={recibo_num}')
    warnings = []
    try:
        app._cheques_eliminar_por_recibo(sel_norm, int(recibo_num), old_recibo_snapshot)
    except Exception as exc:
        warnings.append(f'No se pudieron actualizar los cheques anteriores del recibo: {exc}')
    cheque_rows = _cheque_rows_from_recibo(recibo, cliente)
    if cheque_rows:
        try:
            app._append_cheques_excel(cheque_rows)
        except Exception as exc:
            warnings.append(f'No se pudieron guardar los cheques editados en CHEQUES.xlsx: {exc}')
    try:
        _touch_operational_sync(app, 'recibos', f'editar numero={recibo_num}')
    except Exception:
        pass

    return {'recibo': recibo, 'ruta_pdf': ruta_nueva, 'warnings': warnings}



def _stmt_num_int(stmt: dict) -> int:
    try:
        return int((stmt or {}).get('num', 0) or 0)
    except Exception:
        return 0


def _resumen_charge_totals_from_items(stmt: dict, items_by_id: dict[int, dict]) -> tuple[list[int], float, float]:
    ids: list[int] = []
    sum_items = 0.0
    sum_iva = 0.0
    for raw_id in ((stmt or {}).get('item_ids', []) or []):
        try:
            iid = int(raw_id)
        except Exception:
            continue
        it = items_by_id.get(iid)
        if not isinstance(it, dict):
            continue
        ids.append(iid)
        try:
            monto = float(it.get('monto', 0.0) or 0.0)
        except Exception:
            monto = 0.0
        try:
            iva_pct = float(it.get('iva_pct', 0.0) or 0.0)
        except Exception:
            iva_pct = 0.0
        sum_items += monto
        sum_iva += monto * (iva_pct / 100.0)
    return ids, float(sum_items), float(sum_iva)


def _resumen_recibo_totals(stmt_num: int, recs: list[dict]) -> tuple[list[int], float]:
    nums: list[int] = []
    total = 0.0
    for r in list(recs or []):
        try:
            if int(r.get('applied_stmt', 0) or 0) != int(stmt_num):
                continue
        except Exception:
            continue
        try:
            num = int(r.get('numero', 0) or 0)
        except Exception:
            num = 0
        if num:
            nums.append(num)
        try:
            total += float(r.get('monto_total', 0.0) or 0.0)
        except Exception:
            continue
    return nums, float(total)


def _resumen_original_carry_map(stmts: list[dict]) -> dict[int, float]:
    carry_map: dict[int, float] = {}
    prev_total = 0.0
    for st in sorted(list(stmts or []), key=_stmt_num_int):
        if str(st.get('kind', 'RESUMEN')).upper() != 'RESUMEN':
            continue
        num = _stmt_num_int(st)
        try:
            saldo_prev = float(st.get('saldo_pend_anterior', 0.0) or 0.0)
        except Exception:
            saldo_prev = 0.0
        carry_map[num] = float(saldo_prev - prev_total)
        try:
            prev_total = float(st.get('total', 0.0) or 0.0)
        except Exception:
            prev_total = 0.0
    return carry_map


def _resumen_rebuild_following_state(app, *, sel_norm: str, deleted_stmt_num: int, transfer_to_future: float = 0.0, original_carry_map: dict[int, float] | None = None) -> None:
    """Recalcula resúmenes posteriores para mantener el saldo actual consistente.

    transfer_to_future conserva el efecto no-cargo del resumen eliminado:
    carry previo del resumen eliminado menos recibos incluidos en ese resumen.
    """
    obj = app._res_get_obj(sel_norm)
    recs = app._rec_list(sel_norm)
    carry_map = dict(original_carry_map or {}) if original_carry_map is not None else _resumen_original_carry_map(obj.get('stmts', []) or [])

    items_by_id: dict[int, dict] = {}
    for it in list(obj.get('items', []) or []):
        try:
            items_by_id[int(it.get('id'))] = it
        except Exception:
            continue

    resumenes = [s for s in (obj.get('stmts', []) or []) if str(s.get('kind', 'RESUMEN')).upper() == 'RESUMEN']
    resumenes.sort(key=_stmt_num_int)

    running_total = 0.0
    transfer_pending = float(transfer_to_future or 0.0)
    consumed_transfer = False

    for st in resumenes:
        num = _stmt_num_int(st)
        extra = 0.0
        if (not consumed_transfer) and num > int(deleted_stmt_num):
            extra = transfer_pending
            consumed_transfer = True
        carry_before = float(carry_map.get(num, 0.0) or 0.0) + float(extra)
        item_ids, sum_items, sum_iva = _resumen_charge_totals_from_items(st, items_by_id)
        recibo_nums, sum_recibos = _resumen_recibo_totals(num, recs)
        st['item_ids'] = item_ids
        st['recibo_nums'] = recibo_nums
        st['saldo_pend_anterior'] = float(running_total + carry_before)
        st['sum_items'] = float(sum_items)
        st['sum_recibos'] = float(sum_recibos)
        st['subtotal'] = float(st['saldo_pend_anterior'] + sum_items)
        st['iva'] = float(sum_iva)
        st['total'] = float(st['subtotal'] + sum_iva - sum_recibos)
        running_total = float(st['total'])

    # Si no existe un resumen posterior que pueda absorber la transferencia,
    # se conserva en saldo_base para que el saldo actual siga siendo correcto.
    if transfer_pending and not consumed_transfer:
        obj['saldo_base'] = float(obj.get('saldo_base', 0.0) or 0.0) + float(transfer_pending)

    # Mantener los snapshots SALDO_PEND coherentes con el saldo a la fecha.
    prev_total = 0.0
    for st in sorted(list(obj.get('stmts', []) or []), key=_stmt_num_int):
        if str(st.get('kind', 'RESUMEN')).upper() == 'RESUMEN':
            try:
                prev_total = float(st.get('total', 0.0) or 0.0)
            except Exception:
                prev_total = 0.0
            continue
        if str(st.get('kind', '')).upper() == 'SALDO_PEND':
            st['saldo_pend_anterior'] = float(prev_total)
            st['sum_items'] = 0.0
            st['sum_recibos'] = 0.0
            st['subtotal'] = float(prev_total)
            st['iva'] = 0.0
            st['total'] = float(prev_total)


def _resumen_rebuild_for_receipt_change(app, *, sel_norm: str, stmt_nums: list[int] | None = None) -> bool:
    sel_norm = _stable_client_key(sel_norm)
    nums = sorted({int(n) for n in (stmt_nums or []) if str(n).strip() and int(n) > 0})
    if not sel_norm or not nums:
        return False
    obj = app._res_get_obj(sel_norm)
    carry_map = _resumen_original_carry_map(obj.get('stmts', []) or [])
    # Recalcula la cadena completa usando los recibos actuales, para que cualquier
    # cambio de monto en un recibo ya aplicado a resumen impacte en ese resumen
    # y en todos los posteriores.
    _resumen_rebuild_following_state(
        app,
        sel_norm=sel_norm,
        deleted_stmt_num=min(nums) - 1,
        transfer_to_future=0.0,
        original_carry_map=carry_map,
    )
    return True

def svc_resumen_guardar_saldo_pendiente(app, *, sel_norm: str, cliente: dict, fecha: str) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    cliente = cliente or _buscar_cliente(app, sel_norm)
    if not sel_norm or not cliente:
        raise ValueError('Cliente inválido para guardar saldo pendiente.')

    calc = app._calc_resumen(sel_norm)
    saldo = float(calc['saldo_pend'])
    if saldo <= 0:
        raise ValueError('Este cliente no tiene saldo pendiente.')

    snapshots = _snapshot_domain_state(app, sel_norm=sel_norm, resumenes=True)
    obj = app._res_get_obj(sel_norm)
    stmt_num = int(app.resumenes.setdefault('_meta', {}).get('next_stmt_num', 1) or 1)
    stmt = {
        'num': stmt_num,
        'fecha': (str(fecha or '').strip() or hoy_str()),
        'iva_pct': 0.0,
        'kind': 'SALDO_PEND',
        'saldo_pend_anterior': float(saldo),
        'sum_items': 0.0,
        'sum_recibos': 0.0,
        'subtotal': float(saldo),
        'iva': 0.0,
        'total': float(saldo),
        'paid': True,
        'paid_fecha': hoy_str(),
        'item_ids': [],
        'recibo_nums': [],
        'pdf_path': '',
    }

    ruta_pdf = app._generar_pdf_resumen(cliente, stmt, [], [])
    stmt['pdf_path'] = ruta_pdf

    try:
        app.resumenes.setdefault('_meta', {}).setdefault('next_stmt_num', 1)
        app.resumenes['_meta']['next_stmt_num'] = stmt_num + 1
        obj.setdefault('stmts', []).append(stmt)
        _persist_payloads(app, {'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm)})
    except Exception:
        _restore_state(app, snapshots)
        try:
            app._safe_delete_file(ruta_pdf)
        except Exception:
            pass
        raise

    return {'stmt': stmt, 'ruta_pdf': ruta_pdf}


def svc_resumen_generar(app, *, sel_norm: str, cliente: dict, fecha: str, iva_pct: float | None = None) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    cliente = cliente or _buscar_cliente(app, sel_norm)
    if not sel_norm or not cliente:
        raise ValueError('Cliente inválido para generar resumen.')

    snapshots = _snapshot_domain_state(app, sel_norm=sel_norm, resumenes=True, recibos=True)
    obj = app._res_get_obj(sel_norm)
    if iva_pct is not None:
        try:
            obj['iva_pct'] = float(iva_pct or 0.0)
        except Exception:
            pass

    calc = app._calc_resumen(sel_norm)
    new_items = calc['new_items']
    new_recs = calc['new_recs']
    if not new_items and not new_recs and float(calc['saldo_pend_anterior']) <= 0:
        raise ValueError('No hay saldo pendiente ni movimientos nuevos.')

    stmt_num = int(app.resumenes.setdefault('_meta', {}).get('next_stmt_num', 1) or 1)
    stmt = {
        'num': stmt_num,
        'fecha': (str(fecha or '').strip() or hoy_str()),
        'iva_pct': (
            list({float(it.get('iva_pct', obj.get('iva_pct', 0.0)) or obj.get('iva_pct', 0.0)) for it in new_items})[0]
            if len({float(it.get('iva_pct', obj.get('iva_pct', 0.0)) or obj.get('iva_pct', 0.0)) for it in new_items}) == 1 else None
        ),
        'kind': 'RESUMEN',
        'saldo_pend_anterior': float(calc['saldo_pend_anterior']),
        'sum_items': float(sum(float(it.get('monto', 0.0) or 0.0) for it in new_items)),
        'sum_recibos': float(sum(float(r.get('monto_total', 0.0) or 0.0) for r in new_recs)),
        'subtotal': float(calc['saldo_pend_anterior'] + calc['subtotal_new']),
        'iva': float(calc['iva_new']),
        'total': float(calc['saldo_pend']),
        'paid': False,
        'paid_fecha': None,
        'item_ids': [it.get('id') for it in new_items],
        'recibo_nums': [r.get('numero') for r in new_recs],
        'pdf_path': '',
    }

    ruta_pdf = app._generar_pdf_resumen(cliente, stmt, new_items, new_recs)
    stmt['pdf_path'] = ruta_pdf

    try:
        app.resumenes.setdefault('_meta', {}).setdefault('next_stmt_num', 1)
        app.resumenes['_meta']['next_stmt_num'] = stmt_num + 1
        obj.setdefault('stmts', []).append(stmt)
        ids = set(stmt['item_ids'])
        for it in obj.get('items', []):
            if it.get('id') in ids:
                it['stmt_num'] = stmt_num
        for r in new_recs:
            r['applied_stmt'] = stmt_num
        obj['saldo_base'] = 0.0
        _persist_payloads(app, {
            'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm),
            'recibos': _collection_payload_for_persist(app, 'recibos', sel_norm),
        })
    except Exception:
        _restore_state(app, snapshots)
        try:
            app._safe_delete_file(ruta_pdf)
        except Exception:
            pass
        raise

    return {'stmt': stmt, 'ruta_pdf': ruta_pdf}


def svc_resumen_delete_preview(app, *, sel_norm: str, stmt_num: int) -> dict[str, Any] | None:
    sel_norm = _stable_client_key(sel_norm)
    if not sel_norm:
        return None
    obj = app._res_get_obj(sel_norm)
    stmts = list(obj.get('stmts', []) or [])
    stmt = next((s for s in stmts if int(s.get('num', -1) or -1) == int(stmt_num)), None)
    if not stmt:
        return None
    kind = str(stmt.get('kind', 'RESUMEN')).upper()
    resumenes = []
    for s in stmts:
        try:
            if str(s.get('kind', 'RESUMEN')).upper() == 'RESUMEN':
                resumenes.append(s)
        except Exception:
            continue
    latest_resumen_num = None
    if resumenes:
        try:
            latest_resumen_num = max(int(s.get('num', 0) or 0) for s in resumenes)
        except Exception:
            try:
                latest_resumen_num = int(resumenes[-1].get('num', 0) or 0)
            except Exception:
                latest_resumen_num = None
    is_latest_resumen = (kind == 'RESUMEN' and latest_resumen_num is not None and int(stmt.get('num', -1) or -1) == int(latest_resumen_num))
    return {'stmt': stmt, 'kind': kind, 'is_latest_resumen': bool(is_latest_resumen)}


def svc_resumen_eliminar(app, *, sel_norm: str, stmt_num: int) -> dict[str, Any]:
    sel_norm = _stable_client_key(sel_norm)
    if not sel_norm:
        raise ValueError('Cliente inválido para eliminar resumen.')
    preview = svc_resumen_delete_preview(app, sel_norm=sel_norm, stmt_num=stmt_num)
    if not preview:
        raise ValueError('No se encontró el resumen.')

    snapshots = _snapshot_domain_state(app, sel_norm=sel_norm, resumenes=True, recibos=True)
    obj = app._res_get_obj(sel_norm)
    stmts = list(obj.get('stmts', []) or [])
    stmt = next((s for s in stmts if int(s.get('num', -1) or -1) == int(stmt_num)), None)
    if stmt is None:
        raise ValueError('No se encontró el resumen.')
    kind = str(stmt.get('kind', 'RESUMEN')).upper()
    is_latest_resumen = bool(preview.get('is_latest_resumen'))
    pdf_path = str(stmt.get('pdf_path', '') or '')
    recibos_cambiados = False
    items_eliminados = 0

    try:
        if kind == 'RESUMEN':
            original_carry_map = _resumen_original_carry_map(stmts)
            prev_total = 0.0
            prev_resumenes = []
            for s in stmts:
                try:
                    if str(s.get('kind', 'RESUMEN')).upper() == 'RESUMEN' and int(s.get('num', 0) or 0) < int(stmt_num):
                        prev_resumenes.append(s)
                except Exception:
                    continue
            if prev_resumenes:
                try:
                    prev_stmt = max(prev_resumenes, key=lambda s: int(s.get('num', 0) or 0))
                except Exception:
                    prev_stmt = prev_resumenes[-1]
                try:
                    prev_total = float(prev_stmt.get('total', 0.0) or 0.0)
                except Exception:
                    prev_total = 0.0

            try:
                carry_before = float(stmt.get('saldo_pend_anterior', 0.0) or 0.0) - float(prev_total)
            except Exception:
                carry_before = 0.0
            try:
                transfer_to_future = float(carry_before) - float(stmt.get('sum_recibos', 0.0) or 0.0)
            except Exception:
                transfer_to_future = float(carry_before)

            ids = set()
            for raw_id in (stmt.get('item_ids', []) or []):
                try:
                    ids.add(int(raw_id))
                except Exception:
                    continue
            items_actuales = list(obj.get('items', []) or [])
            items_filtrados = []
            for it in items_actuales:
                try:
                    iid = int(it.get('id'))
                except Exception:
                    items_filtrados.append(it)
                    continue
                if iid in ids and int(it.get('stmt_num') or 0) == int(stmt_num):
                    items_eliminados += 1
                    continue
                items_filtrados.append(it)
            obj['items'] = items_filtrados

            for r in app._rec_list(sel_norm):
                try:
                    if str(r.get('applied_stmt')) == str(stmt_num):
                        r['applied_stmt'] = 'RECIBO'
                        recibos_cambiados = True
                except Exception:
                    continue

            obj['stmts'] = [s for s in stmts if int(s.get('num', -1) or -1) != int(stmt_num)]
            _resumen_rebuild_following_state(app, sel_norm=sel_norm, deleted_stmt_num=int(stmt_num), transfer_to_future=float(transfer_to_future), original_carry_map=original_carry_map)
        else:
            obj['stmts'] = [s for s in stmts if int(s.get('num', -1) or -1) != int(stmt_num)]

        try:
            app._res_actualizar_stmts_pagados(sel_norm, fecha=None)
        except Exception:
            pass
        payloads = {'resumenes': _collection_payload_for_persist(app, 'resumenes', sel_norm)}
        if recibos_cambiados:
            payloads['recibos'] = _collection_payload_for_persist(app, 'recibos', sel_norm)
        _persist_payloads(app, payloads)
    except Exception:
        _restore_state(app, snapshots)
        raise

    if pdf_path:
        try:
            app._safe_delete_file(pdf_path)
        except Exception:
            pass

    return {'is_latest_resumen': is_latest_resumen, 'kind': kind, 'items_eliminados': int(items_eliminados), 'recibos_reasignados': bool(recibos_cambiados)}


def svc_caja_agregar_manual(app, *, descripcion: str, debe: float = 0.0, haber: float = 0.0, fecha: str | None = None) -> dict[str, Any]:
    snapshots = _snapshot_domain_state(app, caja=True)
    try:
        mid = _caja_add_mov_in_memory(app, descripcion=str(descripcion or '').strip(), debe=float(debe or 0.0), haber=float(haber or 0.0), fecha=fecha or hoy_str(), ref='')
        _persist_payloads(app, {'caja': app.caja})
    except Exception:
        _restore_state(app, snapshots)
        raise
    return {'mov_id': mid}


def svc_caja_borrar_mov(app, *, mov_id: int) -> dict[str, Any]:
    snapshots = _snapshot_domain_state(app, caja=True)
    try:
        removed = _caja_remove_mov_in_memory(app, mov_id=int(mov_id))
        _persist_payloads(app, {'caja': app.caja})
    except Exception:
        _restore_state(app, snapshots)
        raise
    return {'removed': bool(removed)}

def _sync_compras_excel_safe(app) -> None:
    try:
        syncer = getattr(app, '_sync_compras_excel', None)
        if callable(syncer):
            syncer()
    except Exception:
        pass



def _next_compra_pedido_codigo(compras: dict) -> str:
    compras.setdefault('_meta', {}).setdefault('next_pedido', 1)
    num = int(compras['_meta'].get('next_pedido') or 1)
    compras['_meta']['next_pedido'] = num + 1
    return f'PED-{num:06d}'


def _unique_compra_pdf_path(base_dir: str, proveedor: str, pedido_codigo: str) -> str:
    import os

    stamp = _dt.datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    base = f"PEDIDO_{sanitize_name(proveedor)}_{pedido_codigo}_{stamp}"
    ruta = os.path.join(base_dir, base + '.pdf')
    idx = 1
    while os.path.exists(ruta):
        ruta = os.path.join(base_dir, f'{base}_{idx}.pdf')
        idx += 1
    return ruta



def _listas_try_register_history(app, accion: str, *, lista_idx: int | None = None, row: Any = None, before: Any = None, after: Any = None, extra: dict[str, Any] | None = None) -> None:
    try:
        fn = getattr(app, '_listas_historial_registrar', None)
        if callable(fn):
            fn(accion, lista_idx=lista_idx, row=row, before=before, after=after, extra=dict(extra or {}))
    except Exception:
        pass

def svc_lista_guardar_actual(app) -> dict[str, Any]:
    payload = list(getattr(app, 'listas', []) or [])
    snapshot = copy.deepcopy(payload)
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': payload, 'productos': getattr(app, 'productos', {})})
    except Exception:
        try:
            app.listas = snapshot
        except Exception:
            pass
        if productos_snapshot is not None:
            try:
                app.productos = productos_snapshot
            except Exception:
                pass
        raise
    _refresh_ui_domains(app, 'listas', 'productos')
    _listas_try_register_history(app, 'GUARDAR_LISTAS', extra={'total_listas': len(list(getattr(app, 'listas', []) or []))})
    return {'ok': True, 'listas': app.listas}


def svc_lista_importar(app, *, lista_data: dict[str, Any]) -> dict[str, Any]:
    nueva = copy.deepcopy(dict(lista_data or {}))
    nueva.setdefault('nombre', 'Lista')
    nueva.setdefault('moneda', 'AR$')
    nueva.setdefault('price_keys', ['PRECIO'])
    keys = list(nueva.get('price_keys') or ['PRECIO'])
    nueva['price_keys'] = keys
    nueva.setdefault('selected_key', keys[0] if keys else 'PRECIO')
    nueva.setdefault('rows', [])

    listas = getattr(app, 'listas', [])
    snapshot = _snapshot_attr(app, 'listas')
    listas.append(nueva)
    idx = len(listas) - 1
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': app.listas, 'productos': getattr(app, 'productos', {})})
    except Exception:
        app.listas = snapshot
        if productos_snapshot is not None:
            app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'listas', 'productos', selected_idx=idx)
    _listas_try_register_history(app, 'IMPORTAR_LISTA', lista_idx=idx, extra={'lista_nombre': str(nueva.get('nombre', '') or ''), 'filas': len(list(nueva.get('rows', []) or []))})
    return {'ok': True, 'lista': nueva, 'index': idx}


def svc_lista_crear(app, *, nombre: str, price_key: str = 'PRECIO', moneda: str = 'AR$') -> dict[str, Any]:
    nombre = str(nombre or '').strip()
    if not nombre:
        raise ValueError('Ingresá un nombre de lista.')
    price_key = str(price_key or 'PRECIO').strip().upper() or 'PRECIO'
    moneda = str(moneda or 'AR$').strip()
    if moneda not in ('AR$', 'U$D'):
        moneda = 'AR$'
    return svc_lista_importar(app, lista_data={
        'nombre': nombre,
        'moneda': moneda,
        'price_keys': [price_key],
        'selected_key': price_key,
        'rows': [],
    })


def svc_lista_renombrar(app, *, lista_idx: int, nombre: str) -> dict[str, Any]:
    listas = getattr(app, 'listas', [])
    if lista_idx < 0 or lista_idx >= len(listas):
        raise ValueError('Lista no encontrada.')
    nombre = str(nombre or '').strip()
    if not nombre:
        raise ValueError('Ingresá un nombre válido.')
    snapshot = _snapshot_attr(app, 'listas')
    lst = listas[lista_idx]
    anterior = str(lst.get('nombre', '') or '')
    lst['nombre'] = nombre
    _persist_service_rule(app, 'listas', snapshot=snapshot, selected_idx=lista_idx)
    _listas_try_register_history(app, 'RENOMBRAR_LISTA', lista_idx=lista_idx, extra={'old_name': anterior, 'new_name': nombre})
    return {'ok': True, 'index': lista_idx, 'old_name': anterior, 'new_name': nombre}


def svc_lista_eliminar(app, *, lista_idx: int) -> dict[str, Any]:
    listas = getattr(app, 'listas', [])
    if lista_idx < 0 or lista_idx >= len(listas):
        raise ValueError('Lista no encontrada.')
    snapshot = _snapshot_attr(app, 'listas')
    borrada = copy.deepcopy(listas[lista_idx])
    listas.pop(lista_idx)
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': app.listas, 'productos': getattr(app, 'productos', {})})
    except Exception:
        app.listas = snapshot
        if productos_snapshot is not None:
            app.productos = productos_snapshot
        raise
    idx_refresh = min(lista_idx, len(listas) - 1) if listas else None
    _refresh_ui_domains(app, 'listas', 'productos', selected_idx=idx_refresh)
    _listas_try_register_history(app, 'ELIMINAR_LISTA', lista_idx=lista_idx, extra={'lista_nombre': str(borrada.get('nombre', '') or ''), 'filas': len(list(borrada.get('rows', []) or []))})
    return {'ok': True, 'index': lista_idx, 'lista': borrada}


def svc_lista_producto_agregar(app, *, lista_idx: int, codigo: str, descripcion: str, precio: float, price_key: str | None = None) -> dict[str, Any]:
    listas = getattr(app, 'listas', [])
    if lista_idx < 0 or lista_idx >= len(listas):
        raise ValueError('Lista no encontrada.')
    lst = listas[lista_idx]
    key = str(price_key or lst.get('selected_key') or (lst.get('price_keys') or ['PRECIO'])[0]).strip() or 'PRECIO'
    codigo = str(codigo or '').strip()
    descripcion = str(descripcion or '').strip()
    if not codigo:
        raise ValueError('Ingresá un código.')
    if not descripcion:
        raise ValueError('Ingresá una descripción.')
    snapshot = _snapshot_attr(app, 'listas')
    item = {'codigo': codigo, 'descripcion': descripcion, 'prices': {key: float(precio or 0.0)}}
    lst.setdefault('rows', []).append(item)
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': app.listas, 'productos': getattr(app, 'productos', {})})
    except Exception:
        app.listas = snapshot
        if productos_snapshot is not None:
            app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'listas', 'productos', selected_idx=lista_idx)
    _listas_try_register_history(app, 'AGREGAR_PRODUCTO_LISTA', lista_idx=lista_idx, row=item, after=item, extra={'price_key': key})
    return {'ok': True, 'index': lista_idx, 'row': item}


def svc_lista_producto_editar(app, *, lista_idx: int, row_idx: int, codigo: str, descripcion: str, precio: float, price_key: str | None = None) -> dict[str, Any]:
    listas = getattr(app, 'listas', [])
    if lista_idx < 0 or lista_idx >= len(listas):
        raise ValueError('Lista no encontrada.')
    lst = listas[lista_idx]
    rows = lst.get('rows', []) or []
    if row_idx < 0 or row_idx >= len(rows):
        raise ValueError('Producto no encontrado.')
    key = str(price_key or lst.get('selected_key') or (lst.get('price_keys') or ['PRECIO'])[0]).strip() or 'PRECIO'
    codigo = str(codigo or '').strip()
    descripcion = str(descripcion or '').strip()
    if not codigo:
        raise ValueError('Ingresá un código.')
    if not descripcion:
        raise ValueError('Ingresá una descripción.')
    snapshot = _snapshot_attr(app, 'listas')
    row = rows[row_idx]
    row_before = copy.deepcopy(row)
    row['codigo'] = codigo
    row['descripcion'] = descripcion
    row.setdefault('prices', {})[key] = float(precio or 0.0)
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': app.listas, 'productos': getattr(app, 'productos', {})})
    except Exception:
        app.listas = snapshot
        if productos_snapshot is not None:
            app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'listas', 'productos', selected_idx=lista_idx)
    _listas_try_register_history(app, 'EDITAR_PRODUCTO_LISTA', lista_idx=lista_idx, row=row, before=row_before, after=row, extra={'row_idx': row_idx, 'price_key': key})
    return {'ok': True, 'index': lista_idx, 'row_idx': row_idx, 'row': row}


def svc_lista_producto_eliminar(app, *, lista_idx: int, row_idx: int) -> dict[str, Any]:
    listas = getattr(app, 'listas', [])
    if lista_idx < 0 or lista_idx >= len(listas):
        raise ValueError('Lista no encontrada.')
    lst = listas[lista_idx]
    rows = lst.get('rows', []) or []
    if row_idx < 0 or row_idx >= len(rows):
        raise ValueError('Producto no encontrado.')
    snapshot = _snapshot_attr(app, 'listas')
    borrado = copy.deepcopy(rows[row_idx])
    rows.pop(row_idx)
    productos_snapshot = _snapshot_attr(app, 'productos') if hasattr(app, 'productos') else None
    _costos_recalcular_desde_historial(app)
    try:
        _persist_payloads(app, {'listas': app.listas, 'productos': getattr(app, 'productos', {})})
    except Exception:
        app.listas = snapshot
        if productos_snapshot is not None:
            app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'listas', 'productos', selected_idx=lista_idx)
    _listas_try_register_history(app, 'ELIMINAR_PRODUCTO_LISTA', lista_idx=lista_idx, row=borrado, before=borrado, extra={'row_idx': row_idx})
    return {'ok': True, 'index': lista_idx, 'row_idx': row_idx, 'row': borrado}


def _iter_facturas_records(facturas: Any):
    if not isinstance(facturas, dict):
        return
    for rec in list(facturas.get('consumidor_final', []) or []):
        if isinstance(rec, dict):
            yield rec
    cli_map = facturas.get('clientes', {}) or {}
    if isinstance(cli_map, dict):
        for rows in cli_map.values():
            for rec in list(rows or []):
                if isinstance(rec, dict):
                    yield rec


def _factura_num_key(rec: dict) -> tuple[int, int, int]:
    try:
        from gv_core_config import afip_cbte_tipo_num
        tipo_num = int(afip_cbte_tipo_num(str(rec.get('tipo', '') or '')))
    except Exception:
        try:
            tipo_num = int(solo_digitos(str(rec.get('tipo', '0'))) or 0)
        except Exception:
            tipo_num = 0
    try:
        pto = int(solo_digitos(str(rec.get('pto_vta', '0'))) or 0)
    except Exception:
        pto = 0
    try:
        nro = int(solo_digitos(str(rec.get('nro', '0'))) or 0)
    except Exception:
        nro = 0
    return tipo_num, pto, nro


def _factura_buscar_duplicado(facturas: Any, rec: dict) -> dict | None:
    key = _factura_num_key(rec)
    if key[1] <= 0 or key[2] <= 0:
        return None
    rec_id = int(rec.get('id', 0) or 0)
    for other in _iter_facturas_records(facturas):
        try:
            other_id = int(other.get('id', 0) or 0)
        except Exception:
            other_id = 0
        if rec_id and other_id == rec_id:
            continue
        if _factura_num_key(other) == key:
            return other
    return None


def _factura_numeracion_estado(facturas: Any, rec: dict) -> dict[str, str]:
    tipo_num, pto, nro = _factura_num_key(rec)
    if tipo_num <= 0 or pto <= 0 or nro <= 0:
        return {'estado': 'SIN_CONTROL', 'observacion': ''}
    ultimo = 0
    for other in _iter_facturas_records(facturas):
        t, p, n = _factura_num_key(other)
        if t == tipo_num and p == pto and 0 < n < nro and n > ultimo:
            ultimo = n
    if ultimo == 0 and nro > 1:
        return {
            'estado': 'SALTO',
            'observacion': f'Numeración con salto detectado en PV {pto:04d}: el primer comprobante guardado para este tipo es {nro:08d}.',
        }
    if ultimo > 0 and nro > (ultimo + 1):
        return {
            'estado': 'SALTO',
            'observacion': f'Salto detectado en numeración para PV {pto:04d}: último guardado {ultimo:08d}, nuevo {nro:08d}.',
        }
    return {'estado': 'OK', 'observacion': ''}


def _factura_registrar_numerador(facturas: Any, rec: dict) -> None:
    if not isinstance(facturas, dict):
        return
    tipo_num, pto, nro = _factura_num_key(rec)
    if tipo_num <= 0 or pto <= 0 or nro <= 0:
        return
    meta = facturas.setdefault('_meta', {})
    numeradores = meta.setdefault('numeradores', {})
    clave = f'{tipo_num:02d}|{pto:04d}'
    prev = numeradores.get(clave) or {}
    try:
        prev_nro = int(prev.get('ultimo_nro', 0) or 0)
    except Exception:
        prev_nro = 0
    if nro >= prev_nro:
        numeradores[clave] = {
            'tipo': str(rec.get('tipo', '') or ''),
            'pto_vta': f'{pto:04d}',
            'ultimo_nro': nro,
            'talonario_id': str(rec.get('talonario_id', '') or ''),
            'talonario_nombre': str(rec.get('talonario_nombre', '') or ''),
        }


def _venta_signo_desde_comprobante(tipo_comprobante: str) -> int:
    tipo_txt = str(tipo_comprobante or '').strip().upper()
    if 'NOTA DE CRÉDITO' in tipo_txt:
        return -1
    if 'FACTURA' in tipo_txt or 'NOTA DE DÉBITO' in tipo_txt or 'RECIBO' in tipo_txt:
        return 1
    return 0


def _venta_es_ctacte(cond_venta: str) -> bool:
    return 'CUENTA CORRIENTE' in str(cond_venta or '').strip().upper()


def _venta_ref_factura(rec: dict[str, Any]) -> str:
    return f"FACTURA:{int(rec.get('id') or 0)}"


def _venta_ctacte_label(rec: dict[str, Any]) -> str:
    tipo = str(rec.get('tipo', '') or '').strip()
    try:
        pv = int(solo_digitos(str(rec.get('pto_vta', '') or '0')) or 0)
    except Exception:
        pv = 0
    try:
        nro = int(solo_digitos(str(rec.get('nro', '') or '0')) or 0)
    except Exception:
        nro = 0
    if pv > 0 and nro > 0:
        return f"{tipo} {pv:04d}-{nro:08d}".strip()
    if nro > 0:
        return f"{tipo} {nro:08d}".strip()
    return tipo or 'Comprobante'


# ====================== PRO32C / CT ACTE: FACTURA REEMPLAZA REMITO/ORDEN ======================
def _ctacte_item_oculto_por_reemplazo(item: dict | None) -> bool:
    """True si el movimiento original ya fue reemplazado por una factura.

    No se elimina físicamente: queda trazabilidad, pero no debe sumar saldo ni
    aparecer como comprobante cobrable.
    """
    item = item if isinstance(item, dict) else {}
    return bool(
        item.get('ctacte_reemplazado_por_factura')
        or item.get('reemplazado_ctacte')
        or item.get('reemplazado_por_factura_id')
    )


def _ctacte_item_total_bruto_local(obj: dict | None, item: dict | None) -> float:
    obj = obj if isinstance(obj, dict) else {}
    item = item if isinstance(item, dict) else {}
    try:
        base = float(item.get('monto', 0.0) or 0.0)
    except Exception:
        base = 0.0
    try:
        iva = item.get('iva_pct', obj.get('iva_pct', 0.0))
        iva = float(obj.get('iva_pct', 0.0) if iva in (None, '') else iva)
    except Exception:
        iva = 0.0
    return round(float(base) * (1.0 + float(iva) / 100.0), 2)


def _ctacte_item_pagado_monto_local(item: dict | None) -> float:
    item = item if isinstance(item, dict) else {}
    pagos_raw = item.get('pagos_recibos', None)
    if pagos_raw is None:
        pagos_raw = item.get('pagos_parciales', None)
    total = 0.0
    if isinstance(pagos_raw, list):
        for p in list(pagos_raw or []):
            if not isinstance(p, dict):
                continue
            try:
                total += float(p.get('monto', 0.0) or 0.0)
            except Exception:
                pass
    for k in ('monto_pagado', 'pagado_monto', 'importe_pagado'):
        try:
            v = item.get(k, None)
            if v not in (None, ''):
                total = max(float(total), float(v or 0.0))
        except Exception:
            pass
    return round(max(0.0, float(total or 0.0)), 2)


def _ctacte_resolver_cliente_key_factura(app, *, cli_snapshot: dict | None, rec: dict | None, origen_item_ids: list[int] | None = None, remito_rows: list[dict] | None = None) -> str:
    cli_snapshot = cli_snapshot if isinstance(cli_snapshot, dict) else {}
    rec = rec if isinstance(rec, dict) else {}
    # 1) Clave ya guardada en la factura.
    key = str(rec.get('cliente_key', '') or '').strip()
    if key:
        return key
    # 2) CUIT normalizado.
    key = solo_digitos(str(cli_snapshot.get('cuit', '') or rec.get('cuit', '') or ''))
    if key and key != '0':
        return key
    # 3) Remitos ya tienen cliente_key estable, incluso sin CUIT.
    for rr in list(remito_rows or []):
        if not isinstance(rr, dict):
            continue
        key = str(rr.get('cliente_key', '') or '').strip()
        if key:
            return key
    # 4) Buscar el cliente por nombre y generar UID estable si corresponde.
    nombre = str(cli_snapshot.get('nombre', '') or rec.get('cliente', '') or '').strip().casefold()
    if nombre:
        for c in list(getattr(app, 'clientes', []) or []):
            try:
                if str(c.get('nombre', '') or '').strip().casefold() != nombre:
                    continue
                fn = getattr(app, '_cli_key_for_record', None)
                if callable(fn):
                    key = str(fn(c, ensure=True) or '').strip()
                else:
                    key = str(_cli_key_for_record(c, ensure=True) or '').strip()
                if key:
                    return key
            except Exception:
                continue
    # 5) Último recurso: encontrar los ítems origen en alguna cuenta.
    ids = {int(x or 0) for x in list(origen_item_ids or []) if int(x or 0) > 0}
    if ids:
        clientes = ((getattr(app, 'resumenes', {}) or {}).get('clientes', {}) or {})
        if isinstance(clientes, dict):
            for ck, obj in clientes.items():
                try:
                    if any(int((it or {}).get('id') or 0) in ids for it in list((obj or {}).get('items', []) or [])):
                        return str(ck or '').strip()
                except Exception:
                    continue
    return ''


def _ctacte_find_or_create_factura_item(app, *, cliente_key: str, rec: dict, venta_result: dict | None = None) -> dict | None:
    if not cliente_key:
        return None
    obj = app._res_get_obj(cliente_key) if callable(getattr(app, '_res_get_obj', None)) else None
    if not isinstance(obj, dict):
        return None
    items = obj.setdefault('items', [])
    rec_id = int((rec or {}).get('id', 0) or 0)
    venta = (rec or {}).get('venta') if isinstance((rec or {}).get('venta'), dict) else {}
    try:
        venta_item_id = int((venta_result or {}).get('ctacte_item_id', 0) or venta.get('ctacte_item_id', 0) or 0)
    except Exception:
        venta_item_id = 0
    for it in list(items or []):
        try:
            if venta_item_id > 0 and int(it.get('id', 0) or 0) == venta_item_id:
                return it
            if rec_id > 0 and int(it.get('origen_factura_id', 0) or 0) == rec_id:
                return it
        except Exception:
            continue
    # Si la factura no impactó por los flags antiguos de remito/orden, crear el movimiento ahora.
    meta = app.resumenes.setdefault('_meta', {})
    meta.setdefault('next_item_id', 1)
    iid = int(meta.get('next_item_id', 1) or 1)
    meta['next_item_id'] = iid + 1
    try:
        signo = _venta_signo_desde_comprobante((rec or {}).get('tipo', ''))
    except Exception:
        signo = 1
    if signo == 0:
        signo = 1
    try:
        neto = float((rec or {}).get('neto', 0.0) or 0.0)
    except Exception:
        neto = 0.0
    try:
        iva_pct = float((rec or {}).get('iva_pct', 0.0) or 0.0)
    except Exception:
        iva_pct = 0.0
    item = {
        'id': iid,
        'orden': '',
        'factura': _venta_ctacte_label(rec),
        'fecha': str((rec or {}).get('fecha', '') or hoy_str()),
        'monto': float(signo * neto),
        'iva_pct': float(iva_pct),
        'paid': False,
        'stmt_num': None,
        'auto_factura': True,
        'origen_tipo': 'FACTURA',
        'origen_factura_id': rec_id,
        'origen_comprobante': str((rec or {}).get('tipo', '') or ''),
        'cae': str((rec or {}).get('cae', '') or ''),
        'total_factura': float(signo * float((rec or {}).get('total', 0.0) or 0.0)),
        'linked_recibo': None,
        'ctacte_creado_por_reemplazo': True,
    }
    items.append(item)
    venta_meta = (rec or {}).setdefault('venta', {})
    if isinstance(venta_meta, dict):
        venta_meta.update({'modo': 'CTACTE', 'ctacte_item_id': int(iid), 'ctacte_cliente': cliente_key, 'ctacte_reemplazo_origenes': True})
    return item


def _ctacte_generar_resumen_auto_en_memoria(app, *, cliente_key: str, cliente: dict | None, motivo: str = '') -> dict | None:
    """Genera un Resumen nuevo en memoria, sin persistir todavía.

    Se usa dentro de svc_factura_guardar, que luego persiste todo junto.
    """
    if not cliente_key or not callable(getattr(app, '_calc_resumen', None)):
        return None
    cliente = cliente or {}
    calc = app._calc_resumen(cliente_key)
    new_items = list(calc.get('new_items') or [])
    new_recs = list(calc.get('new_recs') or [])
    if not new_items and not new_recs and float(calc.get('saldo_pend_anterior', 0.0) or 0.0) <= 0:
        return None
    obj = app._res_get_obj(cliente_key)
    stmt_num = int(app.resumenes.setdefault('_meta', {}).get('next_stmt_num', 1) or 1)
    stmt = {
        'num': stmt_num,
        'fecha': hoy_str(),
        'iva_pct': (
            list({float(it.get('iva_pct', obj.get('iva_pct', 0.0)) or obj.get('iva_pct', 0.0)) for it in new_items})[0]
            if len({float(it.get('iva_pct', obj.get('iva_pct', 0.0)) or obj.get('iva_pct', 0.0)) for it in new_items}) == 1 else None
        ),
        'kind': 'RESUMEN',
        'saldo_pend_anterior': float(calc.get('saldo_pend_anterior', 0.0) or 0.0),
        'sum_items': float(sum(float(it.get('monto', 0.0) or 0.0) for it in new_items)),
        'sum_recibos': float(sum(float(r.get('monto_total', 0.0) or 0.0) for r in new_recs)),
        'subtotal': float(calc.get('saldo_pend_anterior', 0.0) or 0.0) + float(calc.get('subtotal_new', 0.0) or 0.0),
        'iva': float(calc.get('iva_new', 0.0) or 0.0),
        'total': float(calc.get('saldo_pend', 0.0) or 0.0),
        'paid': False,
        'paid_fecha': None,
        'item_ids': [it.get('id') for it in new_items],
        'recibo_nums': [r.get('numero') for r in new_recs],
        'pdf_path': '',
        'auto_generado_por_factura_reemplazo': True,
        'motivo': str(motivo or 'Factura reemplaza remito/orden de servicio'),
    }
    ruta_pdf = ''
    try:
        if callable(getattr(app, '_generar_pdf_resumen', None)):
            ruta_pdf = app._generar_pdf_resumen(cliente, stmt, new_items, new_recs)
    except Exception as exc:
        try:
            log_event('RESUMEN_AUTO_REEMPLAZO', 'PDF_ERROR', detalle=f'{type(exc).__name__}: {exc}')
        except Exception:
            pass
        ruta_pdf = ''
    stmt['pdf_path'] = ruta_pdf
    app.resumenes.setdefault('_meta', {}).setdefault('next_stmt_num', 1)
    app.resumenes['_meta']['next_stmt_num'] = stmt_num + 1
    obj.setdefault('stmts', []).append(stmt)
    ids = set(stmt.get('item_ids') or [])
    for it in list(obj.get('items', []) or []):
        if it.get('id') in ids:
            it['stmt_num'] = stmt_num
    for r in new_recs:
        r['applied_stmt'] = stmt_num
    obj['saldo_base'] = 0.0
    return stmt


def _ctacte_reemplazar_origenes_por_factura(app, *, cli_snapshot: dict | None, rec: dict, venta_result: dict | None, remito_rows: list[dict] | None, origen_orden_item_ids: list[Any] | None) -> dict[str, Any]:
    """Reemplaza cargos de remitos/órdenes en cuenta corriente por la factura emitida.

    Mantiene trazabilidad y hereda pagos parciales o totales. Los cargos origen se
    marcan como reemplazados para que no dupliquen deuda ni vuelvan a recibos.
    """
    warnings: list[str] = []
    origen_ids: list[int] = []
    for rr in list(remito_rows or []):
        if not isinstance(rr, dict):
            continue
        for x in list(rr.get('ctacte_item_ids') or []):
            try:
                iid = int(x or 0)
            except Exception:
                iid = 0
            if iid > 0 and iid not in origen_ids:
                origen_ids.append(iid)
    for x in list(origen_orden_item_ids or []):
        try:
            iid = int(x or 0)
        except Exception:
            iid = 0
        if iid > 0 and iid not in origen_ids:
            origen_ids.append(iid)
    if not origen_ids:
        return {'changed': False, 'cliente_key': '', 'factura_item_id': 0, 'auto_stmt': None, 'warnings': warnings}

    cliente_key = _ctacte_resolver_cliente_key_factura(app, cli_snapshot=cli_snapshot, rec=rec, origen_item_ids=origen_ids, remito_rows=remito_rows)
    if not cliente_key:
        warnings.append('No se pudo resolver el cliente para reemplazar remitos/órdenes en cuenta corriente.')
        return {'changed': False, 'cliente_key': '', 'factura_item_id': 0, 'auto_stmt': None, 'warnings': warnings}
    obj = app._res_get_obj(cliente_key)
    items = obj.setdefault('items', [])
    origenes: list[dict] = []
    ids_set = set(origen_ids)
    for it in list(items or []):
        try:
            if int(it.get('id', 0) or 0) in ids_set and not _ctacte_item_oculto_por_reemplazo(it):
                origenes.append(it)
        except Exception:
            continue
    if not origenes:
        return {'changed': False, 'cliente_key': cliente_key, 'factura_item_id': 0, 'auto_stmt': None, 'warnings': warnings}

    # GV_FIX_NO_TOCAR_SALDO_SI_YA_PAGADO: si TODOS los ítems de origen ya
    # estaban saldados antes de facturar, no hay nada que "reemplazar": la
    # deuda ya no existe, la factura es solo un comprobante fiscal de algo ya
    # cobrado. Antes, aun con los orígenes 100% pagados, igual se creaba un
    # ítem de factura en cuenta corriente y se ponía el monto original de los
    # orígenes en 0 — eso movía el saldo (a veces se veía como que sumaba,
    # a veces como que restaba, según cómo esos ítems ya estuvieran contados
    # en otros lados). Si ya estaba todo pagado, no se toca la cuenta
    # corriente para nada: se emite la factura y listo.
    todos_pagados = True
    for it in origenes:
        try:
            total_it = _ctacte_item_total_bruto_local(obj, it)
        except Exception:
            total_it = 0.0
        pag_it = _ctacte_item_pagado_monto_local(it)
        ya_pagado = bool(it.get('paid', False)) or pag_it >= max(0.0, total_it - 0.01)
        if not ya_pagado:
            todos_pagados = False
            break
    if todos_pagados:
        # GV_MARCA_INFORMATIVA_SIN_IMPACTO: no se toca monto/iva/paid ni se
        # crea movimiento de factura (nada que afecte el saldo), pero se dejan
        # dos campos puramente informativos para que la pantalla y el PDF
        # puedan mostrar "FACTURADO (tal factura)" igual, a modo de
        # trazabilidad. Estos campos NO son los mismos que usa el cálculo de
        # saldo/deuda (ctacte_reemplazado_por_factura / reemplazado_ctacte),
        # así que no interfieren con ningún total.
        factura_label_info = str((rec or {}).get('factura', '') or _venta_ctacte_label(rec))
        for it in origenes:
            it['facturado_ref'] = factura_label_info
            it['facturado_ref_fecha'] = hoy_str()
        return {'changed': False, 'cliente_key': cliente_key, 'factura_item_id': 0, 'auto_stmt': None, 'warnings': warnings}

    factura_item = _ctacte_find_or_create_factura_item(app, cliente_key=cliente_key, rec=rec, venta_result=venta_result)
    if not isinstance(factura_item, dict):
        warnings.append('No se pudo crear el movimiento de factura en cuenta corriente.')
        return {'changed': False, 'cliente_key': cliente_key, 'factura_item_id': 0, 'auto_stmt': None, 'warnings': warnings}
    try:
        factura_item_id = int(factura_item.get('id', 0) or 0)
    except Exception:
        factura_item_id = 0

    pagos_heredados: list[dict] = []
    recibos_linked: list[int] = []
    monto_pagado_total = 0.0
    total_origenes = 0.0
    all_paid_flag = True
    origen_refs: list[dict] = []
    stmt_nums: list[int] = []
    for it in origenes:
        if factura_item_id and int(it.get('id', 0) or 0) == factura_item_id:
            continue
        total_it = _ctacte_item_total_bruto_local(obj, it)
        total_origenes += total_it
        pag_it = _ctacte_item_pagado_monto_local(it)
        if bool(it.get('paid', False)) and pag_it <= 0.0:
            # Pago heredado sin detalle; se toma como cubierto por el total del origen.
            pag_it = total_it
        if pag_it > 0.0:
            monto_pagado_total += pag_it
        try:
            for p in list(it.get('pagos_recibos') or it.get('pagos_parciales') or []):
                if isinstance(p, dict):
                    pagos_heredados.append(copy.deepcopy(p))
        except Exception:
            pass
        try:
            lr = it.get('linked_recibo')
            if lr not in (None, '', 0):
                lr_i = int(lr)
                if lr_i not in recibos_linked:
                    recibos_linked.append(lr_i)
        except Exception:
            pass
        if not bool(it.get('paid', False)) and pag_it < max(0.0, total_it - 0.01):
            all_paid_flag = False
        try:
            stn = it.get('stmt_num')
            if stn not in (None, ''):
                stn_i = int(stn)
                if stn_i not in stmt_nums:
                    stmt_nums.append(stn_i)
        except Exception:
            pass
        origen_refs.append({
            'id': int(it.get('id', 0) or 0),
            'orden': str(it.get('orden', '') or ''),
            'factura': str(it.get('factura', '') or ''),
            'fecha': str(it.get('fecha', '') or ''),
            'monto': float(it.get('monto', 0.0) or 0.0),
            'iva_pct': float(it.get('iva_pct', 0.0) or 0.0),
            'stmt_num': it.get('stmt_num', None),
            'paid': bool(it.get('paid', False)),
        })

    # Heredar pagos parciales o totales al movimiento de factura.
    try:
        total_factura_item = _ctacte_item_total_bruto_local(obj, factura_item)
    except Exception:
        total_factura_item = float((rec or {}).get('total', 0.0) or 0.0)
    prev_pago_factura = _ctacte_item_pagado_monto_local(factura_item)
    monto_pagado_total = max(float(prev_pago_factura), float(monto_pagado_total))
    if pagos_heredados:
        existentes = list(factura_item.get('pagos_recibos') or [])
        # Evitar duplicados simples por recibo/numero/monto.
        seen = set()
        merged = []
        for p in existentes + pagos_heredados:
            if not isinstance(p, dict):
                continue
            key = (str(p.get('recibo') or p.get('numero') or ''), round(float(safe_float(p.get('monto', 0.0))), 2))
            if key in seen:
                continue
            seen.add(key)
            merged.append(copy.deepcopy(p))
        factura_item['pagos_recibos'] = merged
    if monto_pagado_total > 0.0:
        factura_item['monto_pagado'] = round(min(float(monto_pagado_total), max(float(total_factura_item), float(monto_pagado_total))), 2)
    if recibos_linked:
        factura_item['linked_recibo'] = recibos_linked[0] if len(recibos_linked) == 1 else None
        factura_item['linked_recibos_reemplazados'] = list(recibos_linked)
    factura_item['reemplaza_ctacte_items'] = [int(x) for x in origen_ids]
    factura_item['reemplaza_origenes'] = origen_refs
    factura_item['origen_tipo_reemplazo'] = 'REMITO_ORDEN_SERVICIO'
    factura_item['reemplazo_fecha'] = hoy_str()
    factura_item['ctacte_reemplazo_principal'] = True
    if all_paid_flag or (total_factura_item > 0.0 and monto_pagado_total >= total_factura_item - 0.01):
        factura_item['paid'] = True
        factura_item['paid_by'] = factura_item.get('paid_by') or 'HEREDADO_ORIGEN_FACTURADO'
    else:
        factura_item['paid'] = False

    factura_label = str(factura_item.get('factura', '') or _venta_ctacte_label(rec))
    for it in origenes:
        try:
            iid = int(it.get('id', 0) or 0)
        except Exception:
            iid = 0
        if factura_item_id and iid == factura_item_id:
            continue
        if 'monto_original_reemplazado' not in it:
            it['monto_original_reemplazado'] = float(it.get('monto', 0.0) or 0.0)
        if 'iva_pct_original_reemplazado' not in it:
            it['iva_pct_original_reemplazado'] = float(it.get('iva_pct', 0.0) or 0.0)
        it['ctacte_reemplazado_por_factura'] = True
        it['reemplazado_ctacte'] = True
        it['reemplazado_por_factura_id'] = int((rec or {}).get('id', 0) or 0)
        it['reemplazado_por_factura_item_id'] = int(factura_item_id or 0)
        it['reemplazado_por_factura'] = factura_label
        it['reemplazado_fecha'] = hoy_str()
        # Se excluye de saldos y recibos. No se borra para mantener trazabilidad.
        it['monto'] = 0.0
        it['iva_pct'] = 0.0
        it['paid'] = True
        it['paid_by'] = it.get('paid_by') or f'REEMPLAZADO:{factura_label}'

    # Sacar los ítems reemplazados de resúmenes anteriores. La factura queda como
    # movimiento nuevo para que se genere un nuevo Resumen con la factura como
    # comprobante principal, sin duplicar los remitos/órdenes originales.
    # GV_HIST_FACTURACION: antes de sacarlos, se guarda una copia de referencia
    # (origen_refs, con los montos ORIGINALES previos al reemplazo) en el propio
    # resumen para no perder trazabilidad: no se muestran como línea de deuda
    # (eso rompería el saldo), pero el resumen recuerda qué ítems tuvo y en qué
    # factura terminaron. Se usa solo para mostrar/informar (pantalla y PDF).
    origen_refs_by_id = {int(r.get('id', 0) or 0): r for r in origen_refs}
    for st in list(obj.get('stmts', []) or []):
        try:
            ids = []
            seen = set()
            removidos_este_stmt = []
            for raw in list(st.get('item_ids') or []):
                try:
                    val = int(raw)
                except Exception:
                    continue
                if val in ids_set:
                    removidos_este_stmt.append(val)
                    continue
                if val not in seen:
                    ids.append(val); seen.add(val)
            st['item_ids'] = ids
            if removidos_este_stmt:
                historial = list(st.get('items_facturados_historial') or [])
                ya_registrados = {int(h.get('id', 0) or 0) for h in historial if isinstance(h, dict)}
                for val in removidos_este_stmt:
                    if val in ya_registrados:
                        continue
                    ref = dict(origen_refs_by_id.get(val) or {'id': val})
                    ref['factura'] = factura_label
                    ref['factura_id'] = factura_item_id
                    ref['reemplazado_fecha'] = hoy_str()
                    historial.append(ref)
                st['items_facturados_historial'] = historial
        except Exception:
            continue

    try:
        updater = getattr(app, '_res_recalcular_resumenes_por_items_v119im', None)
        if callable(updater):
            updater(cliente_key)
    except Exception as exc:
        warnings.append(f'No se pudo recalcular resúmenes previos automáticamente: {type(exc).__name__}: {exc}')
    try:
        updater2 = getattr(app, '_res_actualizar_stmts_pagados', None)
        if callable(updater2):
            updater2(cliente_key, fecha=hoy_str())
    except Exception:
        pass
    try:
        # Un resumen anterior que quedó sin ítems por el reemplazo no debe aparecer
        # como deuda pendiente. Se mantiene en historial, pero cerrado.
        for _st in list(obj.get('stmts', []) or []):
            try:
                if str((_st or {}).get('kind', 'RESUMEN')).upper() != 'RESUMEN':
                    continue
                if not list((_st or {}).get('item_ids') or []) and abs(float((_st or {}).get('total', 0.0) or 0.0)) <= 0.01:
                    _st['paid'] = True
                    _st['paid_fecha'] = _st.get('paid_fecha') or hoy_str()
            except Exception:
                continue
    except Exception:
        pass

    auto_stmt = None
    try:
        # Generar nuevo resumen sólo si la factura quedó como movimiento nuevo pendiente.
        if factura_item.get('stmt_num') in (None, '') and not bool(factura_item.get('paid', False)):
            cliente = None
            nombre = str((cli_snapshot or {}).get('nombre', '') or (rec or {}).get('cliente', '') or '').strip().casefold()
            for c in list(getattr(app, 'clientes', []) or []):
                if str((c or {}).get('nombre', '') or '').strip().casefold() == nombre:
                    cliente = c
                    break
            if cliente is None:
                cliente = cli_snapshot or {'nombre': str((rec or {}).get('cliente', '') or ''), 'cuit': str((rec or {}).get('cuit', '') or '')}
            auto_stmt = _ctacte_generar_resumen_auto_en_memoria(app, cliente_key=cliente_key, cliente=cliente, motivo=f'Reemplazo automático por {_venta_ctacte_label(rec)}')
    except Exception as exc:
        warnings.append(f'Factura reemplazada, pero no se pudo generar el nuevo resumen automático: {type(exc).__name__}: {exc}')

    venta_meta = (rec or {}).setdefault('venta', {})
    if isinstance(venta_meta, dict):
        venta_meta.update({
            'modo': 'CTACTE',
            'ctacte_item_id': int(factura_item_id or 0),
            'ctacte_cliente': cliente_key,
            'ctacte_reemplazo_origenes': True,
            'ctacte_origen_item_ids': [int(x) for x in origen_ids],
            'ctacte_resumen_auto_num': int((auto_stmt or {}).get('num', 0) or 0) if isinstance(auto_stmt, dict) else 0,
        })
    return {'changed': True, 'cliente_key': cliente_key, 'factura_item_id': int(factura_item_id or 0), 'auto_stmt': auto_stmt, 'warnings': warnings}
# ====================== FIN PRO32C / CT ACTE ======================


def _venta_integrar_caja_ctacte(app, *, cli: dict[str, Any] | None, rec: dict[str, Any], rentabilidad: dict[str, Any] | None = None) -> dict[str, Any]:
    cli = cli or {}
    rec = rec or {}
    rentabilidad = rentabilidad or {}
    warnings: list[str] = []
    signo = _venta_signo_desde_comprobante(rec.get('tipo', ''))
    total = float(rec.get('total', 0) or 0)
    neto = float(rec.get('neto', 0) or 0)
    iva_pct = float(rec.get('iva_pct', 0) or 0)
    cuit_norm = solo_digitos(str((cli.get('cuit', '') if isinstance(cli, dict) else '') or rec.get('cuit', '') or ''))
    result: dict[str, Any] = {
        'applied': False,
        'modo': '',
        'warnings': warnings,
        'caja_applied': False,
        'ctacte_applied': False,
        'caja_mov_id': 0,
        'caja_ref': '',
        'ctacte_item_id': 0,
        'ctacte_cliente': cuit_norm,
        'signo': signo,
    }

    impactar_ctacte = bool(rec.get('impactar_ctacte', True))
    impactar_caja = bool(rec.get('impactar_caja', True))

    venta_meta = {
        'modo': 'SIN_IMPACTO',
        'signo': signo,
        'total': total,
        'cond_venta': str(rec.get('cond_venta', '') or ''),
        'impactar_ctacte': impactar_ctacte,
        'impactar_caja': impactar_caja,
        'caja_mov_id': 0,
        'caja_ref': '',
        'ctacte_item_id': 0,
        'ctacte_cliente': cuit_norm,
        'costo_total': float(rentabilidad.get('costo_total', 0) or 0),
        'margen_estimado': float(rentabilidad.get('margen_estimado', 0) or 0),
    }

    if signo == 0 or abs(total) <= 0.0000001:
        rec['venta'] = venta_meta
        return result

    cond_venta = str(rec.get('cond_venta', '') or '').strip()
    if _venta_es_ctacte(cond_venta):
        if not impactar_ctacte:
            venta_meta['modo'] = 'SIN_IMPACTO'
            warnings.append('Impacto venta: no se registró en cuenta corriente por opción manual.')
            rec['venta'] = venta_meta
            return result
        if not cuit_norm:
            warnings.append('No se pudo registrar la venta en cuenta corriente porque el cliente no tiene CUIT.')
            rec['venta'] = venta_meta
            return result
        if hasattr(app, '_res_get_obj') and callable(getattr(app, '_res_get_obj')):
            obj = app._res_get_obj(cuit_norm)
        else:
            app.resumenes.setdefault('_meta', {}).setdefault('next_item_id', 1)
            app.resumenes.setdefault('clientes', {})
            obj = app.resumenes['clientes'].setdefault(cuit_norm, {'saldo_base': 0.0, 'iva_pct': 0.0, 'items': [], 'stmts': []})
            obj.setdefault('items', [])
            obj.setdefault('stmts', [])
            obj.setdefault('saldo_base', 0.0)
            obj.setdefault('iva_pct', 0.0)
        obj.setdefault('items', [])
        existente = None
        for it in list(obj.get('items', []) or []):
            try:
                if int(it.get('origen_factura_id', 0) or 0) == int(rec.get('id', 0) or 0):
                    existente = it
                    break
            except Exception:
                continue
        if existente is None:
            meta = app.resumenes.setdefault('_meta', {})
            meta.setdefault('next_item_id', 1)
            iid = int(meta.get('next_item_id', 1) or 1)
            meta['next_item_id'] = iid + 1
            item = {
                'id': iid,
                'orden': '',
                'factura': _venta_ctacte_label(rec),
                'fecha': str(rec.get('fecha', '') or hoy_str()),
                'monto': float(signo * neto),
                'iva_pct': iva_pct,
                'paid': False,
                'stmt_num': None,
                'auto_factura': True,
                'origen_tipo': 'FACTURA',
                'origen_factura_id': int(rec.get('id', 0) or 0),
                'origen_comprobante': str(rec.get('tipo', '') or ''),
                'cae': str(rec.get('cae', '') or ''),
                'total_factura': float(signo * total),
                'linked_recibo': None,
            }
            obj['items'].append(item)
            existente = item
        venta_meta.update({
            'modo': 'CTACTE',
            'ctacte_item_id': int(existente.get('id', 0) or 0),
            'ctacte_cliente': cuit_norm,
        })
        result.update({
            'applied': True,
            'modo': 'CTACTE',
            'ctacte_applied': True,
            'ctacte_item_id': int(existente.get('id', 0) or 0),
        })
        warnings.append(f"Impacto venta: registrada en cuenta corriente ({_venta_ctacte_label(rec)}).")
        rec['venta'] = venta_meta
        return result

    if not impactar_caja:
        venta_meta['modo'] = 'SIN_IMPACTO'
        warnings.append('Impacto venta: no se registró en caja por opción manual.')
        rec['venta'] = venta_meta
        return result

    ref = _venta_ref_factura(rec)
    existente_mov = None
    for mv in list((getattr(app, 'caja', {}) or {}).get('movs', []) or []):
        if str(mv.get('ref', '') or '').strip() == ref:
            existente_mov = mv
            break
    desc = _venta_ctacte_label(rec)
    cliente_txt = str((cli.get('nombre', '') if isinstance(cli, dict) else '') or rec.get('cliente', '') or '').strip()
    if cliente_txt:
        desc = f'{desc} - {cliente_txt}'
    if existente_mov is None:
        mov_id = _caja_add_mov_in_memory(
            app,
            descripcion=desc,
            debe=(float(abs(total)) if signo > 0 else 0.0),
            haber=(float(abs(total)) if signo < 0 else 0.0),
            fecha=str(rec.get('fecha', '') or hoy_str()),
            ref=ref,
        )
    else:
        try:
            mov_id = int(existente_mov.get('id', 0) or 0)
        except Exception:
            mov_id = 0
    venta_meta.update({'modo': 'CAJA', 'caja_mov_id': int(mov_id or 0), 'caja_ref': ref})
    result.update({'applied': True, 'modo': 'CAJA', 'caja_applied': True, 'caja_mov_id': int(mov_id or 0), 'caja_ref': ref})
    warnings.append(f"Impacto venta: registrada en caja ({'ingreso' if signo > 0 else 'egreso'}).")
    rec['venta'] = venta_meta
    return result


def svc_factura_guardar(app, *, cli: dict | None, data: dict, pdf_path: str = '') -> dict[str, Any]:
    cli = cli or {}
    data = dict(data or {})
    cuit = solo_digitos((cli.get('cuit', '') if isinstance(cli, dict) else ''))
    is_cf = False
    try:
        is_cf = bool(app._fact_is_cf(cli))
    except Exception:
        is_cf = (not cuit)
    cliente_key = ''
    if not is_cf:
        try:
            cliente_key = str(getattr(app, '_fact_cliente_storage_key')(cli, ensure=False) or '').strip()
        except Exception:
            cliente_key = ''
        if not cliente_key and isinstance(cli, dict):
            try:
                cliente_key = str(_cli_key_for_record(cli, ensure=False) or '').strip()
            except Exception:
                cliente_key = ''
        if not cliente_key:
            nombre_key = str((cli.get('nombre', '') if isinstance(cli, dict) else '') or '').strip()
            if nombre_key:
                cliente_key = f"NOMBRE::{nombre_key.casefold()}"

    facturas = app.facturas
    facturas_snapshot = _snapshot_attr(app, 'facturas')
    stock_snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    resumenes_snapshot = _snapshot_attr(app, 'resumenes')
    recibos_snapshot = _snapshot_attr(app, 'recibos')
    caja_snapshot = _snapshot_attr(app, 'caja')
    remitos_snapshot = _snapshot_attr(app, 'remitos')

    origen_remito_id = int(data.get('origen_remito_id', 0) or 0)
    origen_remito_numero = str(data.get('origen_remito_numero', '') or '')
    origen_remito_modo = str(data.get('origen_remito_modo', '') or '')
    origen_remitos_ids = [int(x or 0) for x in list(data.get('origen_remitos_ids') or []) if int(x or 0) > 0]
    origen_remitos_numeros = [str(x or '') for x in list(data.get('origen_remitos_numeros') or []) if str(x or '').strip()]
    origen_remitos_modos = [str(x or '') for x in list(data.get('origen_remitos_modos') or []) if str(x or '').strip()]
    origen_remitos = copy.deepcopy(list(data.get('origen_remitos') or []))
    if origen_remito_id > 0 and origen_remito_id not in origen_remitos_ids:
        origen_remitos_ids.insert(0, origen_remito_id)
    if origen_remito_numero and origen_remito_numero not in origen_remitos_numeros:
        origen_remitos_numeros.insert(0, origen_remito_numero)
    if origen_remito_modo and origen_remito_modo not in origen_remitos_modos:
        origen_remitos_modos.insert(0, origen_remito_modo)

    origen_orden_servicio_uid = str(data.get('origen_orden_servicio_uid', '') or '')
    origen_orden_servicio_numero = str(data.get('origen_orden_servicio_numero', '') or '')
    origen_orden_servicio_item_resumen_id = int(data.get('origen_orden_servicio_item_resumen_id', 0) or 0)
    origen_ordenes_servicio_uids = list(data.get('origen_ordenes_servicio_uids') or [])
    origen_ordenes_servicio_numeros = list(data.get('origen_ordenes_servicio_numeros') or [])
    origen_ordenes_servicio_item_resumen_ids = list(data.get('origen_ordenes_servicio_item_resumen_ids') or [])
    origen_ordenes_servicio = copy.deepcopy(list(data.get('origen_ordenes_servicio') or []))

    remito_rows: list[dict[str, Any]] = []
    remito_row = None
    if origen_remitos_ids:
        rem_root = getattr(app, 'remitos', {}) or {}
        rem_by_id: dict[int, dict[str, Any]] = {}
        try:
            for _row in list(rem_root.get('items', []) or []):
                try:
                    _id = int(_row.get('id', 0) or 0)
                except Exception:
                    _id = 0
                if _id > 0:
                    rem_by_id[_id] = _row
        except Exception:
            rem_by_id = {}
        for rid in origen_remitos_ids:
            row = rem_by_id.get(int(rid or 0))
            if row is None:
                raise ValueError('Uno de los remitos vinculados ya no existe.')
            estado_rem = str(row.get('estado', '') or '').strip().upper()
            if estado_rem == 'ANULADO':
                raise ValueError(f"El remito {str(row.get('numero', '') or rid)} vinculado está anulado.")
            if estado_rem == 'ABIERTO':
                raise ValueError(f"Primero cerrá el remito {str(row.get('numero', '') or rid)} antes de facturarlo.")
            if bool(row.get('facturado', False)) or bool(list(row.get('facturas_vinculadas') or [])):
                raise ValueError(f"El remito {str(row.get('numero', '') or rid)} vinculado ya está facturado.")
            remito_rows.append(row)
        if origen_remito_id > 0 and len(remito_rows) == 1:
            # Compatibilidad con facturas antiguas de un único remito.
            remito_row = remito_rows[0]
            if not origen_remito_numero:
                origen_remito_numero = str(remito_row.get('numero', '') or '')
            if not origen_remito_modo:
                origen_remito_modo = str(remito_row.get('modo', '') or '')

    cli_snapshot = {
        'nombre': (cli.get('nombre', '') if isinstance(cli, dict) else ''),
        'cuit': (cli.get('cuit', '') if isinstance(cli, dict) else ''),
        'direccion': (cli.get('direccion', '') if isinstance(cli, dict) else ''),
        'localidad': (cli.get('localidad', '') if isinstance(cli, dict) else ''),
        'provincia': (cli.get('provincia', '') if isinstance(cli, dict) else ''),
        'cond_iva': (cli.get('cond_iva', '') if isinstance(cli, dict) else ''),
        'email': (cli.get('email', '') if isinstance(cli, dict) else ''),
        'telefono': (cli.get('telefono', '') if isinstance(cli, dict) else ''),
    }
    emisor_snapshot = {
        'nombre': str(getattr(app, 'empresa_nombre', '') or ''),
        'lineas': list(getattr(app, 'empresa_lineas', []) or []),
        'cuit': str(getattr(app, 'empresa_cuit', '') or ''),
        'cond_iva': str(getattr(app, 'empresa_cond_iva', '') or 'Responsable Inscripto'),
        'ingresos_brutos': str(getattr(app, 'empresa_ingresos_brutos', '') or ''),
        'inicio_actividades': str(getattr(app, 'empresa_inicio_actividades', '') or ''),
    }
    if not emisor_snapshot['nombre']:
        try:
            from gv_core_config import EMPRESA_NOMBRE, EMPRESA_LINEAS, EMPRESA_CUIT, EMPRESA_INGRESOS_BRUTOS, EMPRESA_INICIO_ACTIVIDADES
            emisor_snapshot = {
                'nombre': str(EMPRESA_NOMBRE or ''),
                'lineas': list(EMPRESA_LINEAS or []),
                'cuit': str(EMPRESA_CUIT or ''),
                'cond_iva': 'Responsable Inscripto',
                'ingresos_brutos': str(EMPRESA_INGRESOS_BRUTOS or ''),
                'inicio_actividades': str(EMPRESA_INICIO_ACTIVIDADES or ''),
            }
        except Exception:
            pass

    rec = {
        'id': int(app._fact_next_num()),
        'fecha': data.get('fecha', ''),
        'tipo': data.get('tipo', ''),
        'pto_vta': str(data.get('pto_vta', '')),
        'nro': str(data.get('nro', '')),
        'talonario_id': str(data.get('talonario_id', '') or ''),
        'talonario_nombre': str(data.get('talonario_nombre', '') or ''),
        'cliente': cli_snapshot.get('nombre', ''),
        'cliente_key': cliente_key,
        'cuit': cuit or ('0' if is_cf else ''),
        'concepto': int(data.get('concepto', 1) or 1),
        'periodo_desde': str(data.get('periodo_desde', '') or ''),
        'periodo_hasta': str(data.get('periodo_hasta', '') or ''),
        'vto_pago': str(data.get('vto_pago', '') or ''),
        'cond_venta': str(data.get('cond_venta', '') or ''),
        'impactar_ctacte': bool(data.get('impactar_ctacte', True)),
        'impactar_caja': bool(data.get('impactar_caja', True)),
        'iva_pct': float(data.get('iva_pct', 0) or 0),
        'iva_detalle': copy.deepcopy(list(data.get('iva_detalle') or [])),
        'moneda': str(data.get('moneda', 'PES') or 'PES'),
        'cotizacion_moneda': float(data.get('cotizacion_moneda', 1) or 1),
        'neto': float(data.get('neto', 0) or 0),
        'iva': float(data.get('iva', 0) or 0),
        'total': float(data.get('total', 0) or 0),
        'cae': data.get('cae', ''),
        'cae_vto': data.get('cae_vto', ''),
        'estado': str(data.get('estado', '') or ('AUTORIZADO' if str(data.get('cae', '') or '').strip() else 'GUARDADO')),
        'afip_resultado': str(data.get('afip_resultado', '') or ''),
        'afip_reproceso': str(data.get('afip_reproceso', '') or ''),
        'afip_observaciones': copy.deepcopy(list(data.get('afip_observaciones') or [])),
        'afip_eventos': copy.deepcopy(list(data.get('afip_eventos') or [])),
        'sync_mode': str(data.get('sync_mode', '') or ''),
        'afip_sync_pending': bool(data.get('afip_sync_pending', False)),
        'afip_sync_estado': str(data.get('afip_sync_estado', '') or ''),
        'afip_sync_error': str(data.get('afip_sync_error', '') or ''),
        'afip_sync_intentos': int(data.get('afip_sync_intentos', 0) or 0),
        'afip_sync_ultimo_intento': str(data.get('afip_sync_ultimo_intento', '') or ''),
        'afip_sync_historial': copy.deepcopy(list(data.get('afip_sync_historial') or [])),
        'afip_reconciliacion_estado': str(data.get('afip_reconciliacion_estado', '') or ''),
        'afip_reconciliacion_detalle': str(data.get('afip_reconciliacion_detalle', '') or ''),
        'afip_reconciliacion_fecha': str(data.get('afip_reconciliacion_fecha', '') or ''),
        'contingencia_manual': bool(data.get('contingencia_manual', False)),
        'asoc': copy.deepcopy(data.get('asoc')) if data.get('asoc') else None,
        'pdf_path': pdf_path,
        'pdf_repr_version': '7D',
        'pdf_reimpresiones': 0,
        'cliente_snapshot': cli_snapshot,
        'emisor_snapshot': emisor_snapshot,
        'items': copy.deepcopy(list(data.get('items') or [])),
        'origen_remito_id': origen_remito_id,
        'origen_remito_numero': origen_remito_numero,
        'origen_remito_modo': origen_remito_modo,
        'origen_remitos_ids': copy.deepcopy(origen_remitos_ids),
        'origen_remitos_numeros': copy.deepcopy(origen_remitos_numeros),
        'origen_remitos_modos': copy.deepcopy(origen_remitos_modos),
        'origen_remitos': copy.deepcopy(origen_remitos),
        'omitir_stock_por_remito': bool(data.get('omitir_stock_por_remito', False)),
        'omitir_ctacte_por_remito': bool(data.get('omitir_ctacte_por_remito', False)),
        'origen_orden_servicio_uid': origen_orden_servicio_uid,
        'origen_orden_servicio_numero': origen_orden_servicio_numero,
        'origen_orden_servicio_item_resumen_id': origen_orden_servicio_item_resumen_id,
        'origen_ordenes_servicio_uids': copy.deepcopy(origen_ordenes_servicio_uids),
        'origen_ordenes_servicio_numeros': copy.deepcopy(origen_ordenes_servicio_numeros),
        'origen_ordenes_servicio_item_resumen_ids': copy.deepcopy(origen_ordenes_servicio_item_resumen_ids),
        'origen_ordenes_servicio': copy.deepcopy(origen_ordenes_servicio),
        # PASO 32: trazabilidad explícita para reconstruir el árbol de facturas
        # dentro de Resúmenes de Cuenta, también para comprobantes históricos nuevos.
        'origen_resumen_cuenta': bool(data.get('origen_resumen_cuenta', False)),
        'origen_resumen_cuenta_stmt_nums': copy.deepcopy(list(data.get('origen_resumen_cuenta_stmt_nums') or data.get('origen_resumen_cuenta_stmt_num') or [])) if isinstance(data.get('origen_resumen_cuenta_stmt_nums') or data.get('origen_resumen_cuenta_stmt_num') or [], (list, tuple, set)) else ([int(data.get('origen_resumen_cuenta_stmt_num'))] if str(data.get('origen_resumen_cuenta_stmt_num', '') or '').strip().isdigit() else []),
        'origen_resumen_cuenta_item_ids': copy.deepcopy(list(data.get('origen_resumen_cuenta_item_ids') or [])),
        'omitir_stock_por_orden_servicio': bool(data.get('omitir_stock_por_orden_servicio', False)),
        'omitir_ctacte_por_orden_servicio': bool(data.get('omitir_ctacte_por_orden_servicio', False)),
    }

    dup = _factura_buscar_duplicado(facturas, rec)
    if dup is not None:
        # PASO 36: la emisión online puede haber creado previamente un registro
        # local PENDIENTE con el número reservado. Cuando ARCA devuelve el CAE,
        # se debe completar ESE registro y no intentar insertar otro comprobante.
        # La actualización sólo se permite si coinciden identidad fiscal e importe,
        # y el registro previo aún no tiene CAE (o ya tiene exactamente el mismo).
        cae_nuevo = str(rec.get('cae', '') or '').strip()
        cae_existente = str(dup.get('cae', '') or '').strip()
        cuit_existente = solo_digitos(str(dup.get('cuit', '') or ''))
        cuit_nuevo = solo_digitos(str(rec.get('cuit', '') or ''))
        try:
            total_existente = round(float(dup.get('total', 0) or 0), 2)
            total_nuevo = round(float(rec.get('total', 0) or 0), 2)
        except Exception:
            total_existente = total_nuevo = None
        identidad_coincide = (cuit_existente == cuit_nuevo and total_existente is not None and abs(total_existente-total_nuevo) <= 0.01)
        cae_compatible = bool(cae_nuevo and (not cae_existente or cae_existente == cae_nuevo))
        if not (identidad_coincide and cae_compatible):
            raise ValueError(
                'Ya existe un comprobante con el mismo tipo, punto de venta y número, '
                'pero sus datos o CAE no permiten actualizarlo automáticamente. '
                f'({str(rec.get("tipo", "") or "").strip()} {str(rec.get("pto_vta", "") or "").strip()}-{str(rec.get("nro", "") or "").strip()}).'
            )
        # Mantener el ID original evita duplicar referencias de stock, caja,
        # cuenta corriente, remitos y órdenes vinculadas a la factura pendiente.
        id_original = int(dup.get('id', 0) or 0)
        merged = dict(dup)
        merged.update(rec)
        merged['id'] = id_original or int(rec.get('id', 0) or 0)
        # Conservar trazabilidad/archivos previos cuando la respuesta nueva
        # no trae esos metadatos.
        for _campo in ('afip_sync_historial', 'afip_eventos', 'afip_observaciones'):
            if not merged.get(_campo) and dup.get(_campo):
                merged[_campo] = copy.deepcopy(dup.get(_campo))
        dup.clear()
        dup.update(merged)
        rec = dup
        actualizado_existente = True
    else:
        actualizado_existente = False

    numeracion = _factura_numeracion_estado(facturas, rec)
    rec['numeracion_estado'] = str(numeracion.get('estado', '') or '')
    rec['numeracion_observacion'] = str(numeracion.get('observacion', '') or '')

    if not actualizado_existente:
        if is_cf:
            facturas.setdefault('consumidor_final', []).append(rec)
        else:
            bucket_key = str(cliente_key or cuit or '').strip()
            if not bucket_key:
                raise ValueError('No se pudo resolver la clave interna del cliente para guardar la factura.')
            facturas.setdefault('clientes', {}).setdefault(bucket_key, []).append(rec)
    _factura_registrar_numerador(facturas, rec)

    stock_result = _stock_sync_factura_record(app, rec, data)
    _costos_recalcular_desde_historial(app)
    rentabilidad = _factura_costear_items(app, rec, data)

    # PRO32C: si la factura viene de remitos/órdenes que ya estaban en cuenta
    # corriente, debe reemplazarlos por la factura en vez de duplicar deuda.
    origen_ctacte_item_ids: list[int] = []
    try:
        for _rr in list(remito_rows or []):
            for _x in list((_rr or {}).get('ctacte_item_ids') or []):
                _iid = int(_x or 0)
                if _iid > 0 and _iid not in origen_ctacte_item_ids:
                    origen_ctacte_item_ids.append(_iid)
    except Exception:
        pass
    try:
        for _x in list(origen_ordenes_servicio_item_resumen_ids or []):
            _iid = int(_x or 0)
            if _iid > 0 and _iid not in origen_ctacte_item_ids:
                origen_ctacte_item_ids.append(_iid)
    except Exception:
        pass
    if origen_ctacte_item_ids and _venta_es_ctacte(rec.get('cond_venta', '')) and not data.get('origen_resumen_cuenta'):
        # Versiones anteriores ponían impactar_ctacte=False para evitar duplicación.
        # Ahora lo reactivamos sólo cuando hay CUIT real. Si el cliente no tiene
        # CUIT y Facturación usa '0', no se debe crear movimiento bajo la clave 0:
        # el helper de reemplazo crea la factura bajo la clave interna correcta.
        # EXCEPCIÓN: si la factura viene de un resumen de cuenta ('origen_resumen_cuenta'),
        # el resumen ya trackeó ese ítem (pagado o no) — no hay que reactivar el impacto
        # ni correr el reemplazo de abajo, o se cuenta dos veces.
        _cuit_real_ctacte = solo_digitos(str(cli_snapshot.get('cuit', '') or rec.get('cuit', '') or ''))
        if _cuit_real_ctacte and _cuit_real_ctacte != '0':
            rec['impactar_ctacte'] = True

    venta_result = _venta_integrar_caja_ctacte(app, cli=cli_snapshot, rec=rec, rentabilidad=rentabilidad)
    reemplazo_ctacte_result = {'changed': False, 'cliente_key': '', 'factura_item_id': 0, 'auto_stmt': None, 'warnings': []}
    # GV_FIX_RESUMEN_FACTURA_NO_ES_PAGO_V121: cuando la factura se emite
    # desde un resumen de cuenta, el cargo original YA es el movimiento de
    # cuenta corriente. La factura es su comprobante fiscal, no un pago ni un
    # recibo: no se deben poner en cero los ítems originales ni generar un
    # reemplazo que pueda reducir el saldo visible del resumen. El flujo desde
    # resumen mantiene impactar_ctacte=False y conserva intactos los cargos.
    # Para facturas emitidas desde remitos/órdenes fuera de ese flujo se mantiene
    # la sustitución anterior, que evita duplicar deuda.
    if origen_ctacte_item_ids and _venta_es_ctacte(rec.get('cond_venta', '')):
        if data.get('origen_resumen_cuenta'):
            venta_result.setdefault('warnings', []).append(
                'Factura emitida desde resumen de cuenta: se conserva el saldo original; emitir la factura no registra un pago ni un recibo.'
            )
        else:
            try:
                reemplazo_ctacte_result = _ctacte_reemplazar_origenes_por_factura(
                    app,
                    cli_snapshot=cli_snapshot,
                    rec=rec,
                    venta_result=venta_result,
                    remito_rows=remito_rows,
                    origen_orden_item_ids=origen_ordenes_servicio_item_resumen_ids,
                )
                if reemplazo_ctacte_result.get('changed'):
                    venta_result['ctacte_applied'] = True
                    venta_result['ctacte_cliente'] = str(reemplazo_ctacte_result.get('cliente_key') or venta_result.get('ctacte_cliente') or '')
                    venta_result['ctacte_item_id'] = int(reemplazo_ctacte_result.get('factura_item_id') or venta_result.get('ctacte_item_id') or 0)
                    venta_result.setdefault('warnings', []).append('Cuenta corriente: remitos/órdenes reemplazados automáticamente por la factura.')
            except Exception as exc:
                venta_result.setdefault('warnings', []).append(f'Cuenta corriente: no se pudo reemplazar remitos/órdenes por factura ({type(exc).__name__}: {exc}).')
    if remito_rows:
        factura_ref = {
            'factura_id': int(rec.get('id', 0) or 0),
            'fecha': str(rec.get('fecha', '') or ''),
            'tipo': str(rec.get('tipo', '') or ''),
            'pto_vta': str(rec.get('pto_vta', '') or ''),
            'nro': str(rec.get('nro', '') or ''),
            'cae': str(rec.get('cae', '') or ''),
            'estado': str(rec.get('estado', '') or ''),
            'total': float(rec.get('total', 0.0) or 0.0),
            'pdf_path': str(pdf_path or ''),
        }
        for remito_row in remito_rows:
            refs = list(remito_row.get('facturas_vinculadas') or [])
            key_nuevo = f"{factura_ref.get('factura_id')}|{factura_ref.get('tipo')}|{factura_ref.get('pto_vta')}|{factura_ref.get('nro')}"
            existe = False
            for ref in refs:
                if not isinstance(ref, dict):
                    continue
                key_ref = f"{ref.get('factura_id')}|{ref.get('tipo')}|{ref.get('pto_vta')}|{ref.get('nro')}"
                if key_ref == key_nuevo:
                    existe = True
                    break
            if not existe:
                refs.append(copy.deepcopy(factura_ref))
            remito_row['facturado'] = True
            remito_row['facturado_fecha'] = str(rec.get('fecha', '') or '')
            remito_row['facturacion_estado'] = str(rec.get('estado', '') or '')
            remito_row['factura_vinculada_id'] = int(rec.get('id', 0) or 0)
            remito_row['factura_vinculada_tipo'] = str(rec.get('tipo', '') or '')
            remito_row['factura_vinculada_pto_vta'] = str(rec.get('pto_vta', '') or '')
            remito_row['factura_vinculada_nro'] = str(rec.get('nro', '') or '')
            remito_row['factura_vinculada_cae'] = str(rec.get('cae', '') or '')
            remito_row['facturas_vinculadas'] = refs
            remito_row['updated_at'] = str(data.get('afip_sync_ultimo_intento', '') or rec.get('fecha', '') or '')
    payloads = {'facturas': facturas, 'productos': app.productos}
    if stock_result.get('applied'):
        payloads['stock_movimientos'] = app.stock_movimientos
    if venta_result.get('caja_applied'):
        payloads['caja'] = app.caja
    ctacte_persist_key = str((reemplazo_ctacte_result or {}).get('cliente_key') or venta_result.get('ctacte_cliente') or cuit or '').strip()
    if venta_result.get('ctacte_applied') and ctacte_persist_key:
        payloads['resumenes'] = _collection_payload_for_persist(app, 'resumenes', ctacte_persist_key)
        # Si el resumen automático aplicó recibos nuevos, también se persisten.
        if isinstance((reemplazo_ctacte_result or {}).get('auto_stmt'), dict):
            payloads['recibos'] = _collection_payload_for_persist(app, 'recibos', ctacte_persist_key)
    if remito_rows:
        payloads['remitos'] = app.remitos
    try:
        _persist_payloads(app, payloads)
    except Exception:
        app.facturas = facturas_snapshot
        app.stock_movimientos = stock_snapshot
        app.productos = productos_snapshot
        app.resumenes = resumenes_snapshot
        app.recibos = recibos_snapshot
        app.caja = caja_snapshot
        app.remitos = remitos_snapshot
        raise
    # Facturación puede guardar desde un worker. No se debe invocar Tkinter
    # ni programar callbacks de widgets desde ese hilo: la ventana puede quedar
    # congelada o entrar en una espera cruzada con el bucle principal.
    # En ese flujo, la pantalla se refresca después desde el polling Tk.
    defer_ui_refresh = bool(data.get('_defer_ui_refresh', False))
    if not defer_ui_refresh:
        _refresh_ui_domains(app, 'facturacion', 'productos', 'remitos')
        try:
            if venta_result.get('ctacte_applied') and ctacte_persist_key and _stable_client_key(getattr(app, 'res_sel_norm', '') or '') == _stable_client_key(ctacte_persist_key):
                _run_ui_callback(app, '_res_refresh_all')
        except Exception:
            pass
        try:
            if venta_result.get('ctacte_applied') and ctacte_persist_key and _stable_client_key(getattr(app, 'rec_sel_norm', '') or '') == _stable_client_key(ctacte_persist_key):
                _run_ui_callback(app, '_rec_docs_refrescar')
        except Exception:
            pass
    warnings = list(stock_result.get('warnings') or [])
    warnings.extend(list(venta_result.get('warnings') or []))
    warnings.extend(list((reemplazo_ctacte_result or {}).get('warnings') or []))
    num_obs = str(numeracion.get('observacion', '') or '').strip()
    if num_obs:
        warnings.insert(0, num_obs)
    return {
        'ok': True,
        'record': rec,
        'pdf_path': pdf_path,
        'stock_movimientos': list(stock_result.get('applied') or []),
        'warnings': warnings,
        'rentabilidad': copy.deepcopy(rentabilidad),
        'venta': copy.deepcopy(venta_result),
    }


def svc_compra_agregar(app, *, proveedor: str, codigo: str, descripcion: str, cantidad: float, obs: str = '', fecha: str | None = None, costo_unitario: float = 0.0) -> dict[str, Any]:
    proveedor = str(proveedor or '').strip()
    if not proveedor:
        raise ValueError('Seleccioná un proveedor.')
    if fecha is None:
        fecha = hoy_str()

    compras = app.compras
    compras_snapshot = _snapshot_attr(app, 'compras')
    productos_snapshot = _snapshot_attr(app, 'productos')
    compras.setdefault('_meta', {}).setdefault('next_id', 1)
    cid = int(compras['_meta']['next_id'] or 1)
    costo_unitario = safe_float(costo_unitario)
    if costo_unitario <= 0:
        costo_unitario = _producto_precio_base_desde_listas(app, None, codigo=codigo, descripcion=descripcion)
    item = {
        'id': cid,
        'fecha': fecha,
        'proveedor': proveedor,
        'codigo': _producto_norm_codigo(codigo),
        'descripcion': str(descripcion or '').strip(),
        'cantidad': float(cantidad or 0.0),
        'costo_unitario': costo_unitario,
        'costo_total': float(cantidad or 0.0) * costo_unitario,
        'obs': str(obs or '').strip(),
        'estado': 'PENDIENTE',
        'pedido': '',
    }
    compras['_meta']['next_id'] = cid + 1
    compras.setdefault('items', []).insert(0, item)
    prod_result = _producto_ensure_desde_compra_item(app, item)
    payloads = {'compras': compras}
    if prod_result.get('created') or prod_result.get('updated'):
        payloads['productos'] = app.productos
    try:
        _persist_payloads(app, payloads)
    except Exception:
        app.compras = compras_snapshot
        app.productos = productos_snapshot
        raise
    _refresh_ui_domains(app, 'compras', 'productos')
    return {
        'ok': True,
        'item': item,
        'producto_auto_creado': bool(prod_result.get('created')),
        'producto_actualizado': bool(prod_result.get('updated')),
        'producto': prod_result.get('producto'),
    }


def svc_compra_eliminar(app, *, compra_id: int) -> dict[str, Any]:
    compra_id = int(compra_id)
    compras = app.compras
    items = list(compras.get('items', []) or [])
    item = next((it for it in items if int(it.get('id', -1) or -1) == compra_id), None)
    if item is None:
        raise ValueError('Ítem de compra no encontrado.')

    compras_snapshot = _snapshot_attr(app, 'compras')
    stock_snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    prov_snapshot = copy.deepcopy(getattr(app, 'provdb', {}) or {})
    removidos_stock = _stock_remover_origen(app, origen_tipo='COMPRA', origen_id=compra_id)
    proveedor_result = _compra_revertir_proveedor_docs(app, [item])
    compras['items'] = [it for it in items if int(it.get('id', -1) or -1) != compra_id]
    _costos_recalcular_desde_historial(app)
    payloads = {'compras': compras, 'productos': app.productos}
    if removidos_stock:
        payloads['stock_movimientos'] = app.stock_movimientos
    if proveedor_result.get('removed'):
        app.provdb.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
        payloads['proveedores'] = app.provdb
    try:
        _persist_payloads(app, payloads)
    except Exception:
        app.compras = compras_snapshot
        app.stock_movimientos = stock_snapshot
        app.productos = productos_snapshot
        app.provdb = prov_snapshot
        raise
    refresh_prov = solo_digitos(str(item.get('prov_cuit', '') or ''))
    _refresh_ui_domains(app, 'compras', 'productos', 'proveedores', prov_norm=refresh_prov)
    return {
        'ok': True,
        'item': item,
        'stock_revertido': bool(removidos_stock),
        'proveedor_revertido': bool(proveedor_result.get('removed')),
        'warnings': list(proveedor_result.get('warnings') or []),
    }


def svc_compra_marcar_comprado(app, *, compra_id: int, compra_con_iva: bool = False, iva_pct: float = 0.0) -> dict[str, Any]:
    compra_id = int(compra_id)
    compras = app.compras
    items = compras.get('items', []) or []
    item = next((it for it in items if int(it.get('id', -1) or -1) == compra_id), None)
    if item is None:
        raise ValueError('Ítem de compra no encontrado.')

    pedido = str(item.get('pedido', '') or '').strip()
    if pedido:
        afectados = [it for it in items if str(it.get('pedido', '') or '').strip() == pedido]
    else:
        afectados = [item]

    compra_con_iva = bool(compra_con_iva)
    iva_pct = max(0.0, safe_float(iva_pct or 0.0)) if compra_con_iva else 0.0

    compras_snapshot = _snapshot_attr(app, 'compras')
    stock_snapshot = _snapshot_attr(app, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(app, 'productos')
    prov_snapshot = copy.deepcopy(getattr(app, 'provdb', {}) or {})
    previos = [str(it.get('estado', 'PENDIENTE') or 'PENDIENTE') for it in afectados]
    for it in afectados:
        it['estado'] = 'COMPRADO'
        qty = safe_float(it.get('cantidad', 0))
        costo_u = safe_float(it.get('costo_unitario', 0))
        monto_base = qty * costo_u
        it['costo_total'] = monto_base
        it['compra_con_iva'] = bool(compra_con_iva)
        it['iva_pct_compra'] = float(iva_pct)
        it['iva_monto_compra'] = float(monto_base * (iva_pct / 100.0)) if compra_con_iva else 0.0
        it['prov_monto'] = float(monto_base + it['iva_monto_compra'])
    stock_result = _stock_sync_compra_items(app, afectados)
    proveedor_result = _compra_sync_proveedor_docs(app, afectados)
    _costos_recalcular_desde_historial(app)
    payloads = {'compras': compras, 'productos': app.productos}
    if stock_result.get('applied'):
        payloads['stock_movimientos'] = app.stock_movimientos
    if proveedor_result.get('applied'):
        app.provdb.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
        payloads['proveedores'] = app.provdb
    try:
        _persist_payloads(app, payloads)
    except Exception:
        app.compras = compras_snapshot
        app.stock_movimientos = stock_snapshot
        app.productos = productos_snapshot
        app.provdb = prov_snapshot
        raise
    refresh_prov = ''
    for row in afectados:
        refresh_prov = solo_digitos(str(row.get('prov_cuit', '') or ''))
        if refresh_prov:
            break
    _refresh_ui_domains(app, 'compras', 'productos', 'proveedores', prov_norm=refresh_prov)
    warnings = list(stock_result.get('warnings') or [])
    warnings.extend(list(proveedor_result.get('warnings') or []))
    return {
        'ok': True,
        'item': item,
        'items': afectados,
        'cantidad': len(afectados),
        'pedido': pedido,
        'estado_anterior': previos[0] if previos else 'PENDIENTE',
        'compra_con_iva': bool(compra_con_iva),
        'iva_pct': float(iva_pct),
        'stock_movimientos': list(stock_result.get('applied') or []),
        'proveedor_docs': list(proveedor_result.get('applied') or []),
        'warnings': warnings,
    }


def svc_compra_generar_pedido_pdf(app, *, proveedor: str) -> dict[str, Any]:
    proveedor = str(proveedor or '').strip()
    if not proveedor or proveedor == 'Todos':
        raise ValueError('Elegí un proveedor en el filtro para generar el pedido.')

    compras = app.compras
    items = [
        it for it in (compras.get('items', []) or [])
        if str(it.get('proveedor', '') or '').strip() == proveedor and str(it.get('estado', '') or '').strip().upper() == 'PENDIENTE'
    ]
    if not items:
        raise ValueError('No hay ítems PENDIENTES para ese proveedor.')

    from gv_core_config import CARPETA_COMPRAS
    from gv_core_shared_files import build_shared_document_folder
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    from html import escape
    import os

    shared_folder = build_shared_document_folder(
        app,
        kind='pdf',
        tipo='PEDIDOS DE COMPRA',
        entidad=proveedor,
        fecha=hoy_str(),
        usar_entidad=True,
        usar_fecha=True,
    )
    target_root = shared_folder or CARPETA_COMPRAS
    os.makedirs(target_root, exist_ok=True)
    compras_snapshot = _snapshot_attr(app, 'compras')
    productos_snapshot = _snapshot_attr(app, 'productos')
    pedido_codigo = _next_compra_pedido_codigo(compras)
    productos_creados = 0
    for it in items:
        it['pedido'] = pedido_codigo
        try:
            it['codigo'] = _producto_norm_codigo(it.get('codigo', '') or '')
        except Exception:
            pass
        if _producto_ensure_desde_compra_item(app, it).get('created'):
            productos_creados += 1
    payloads = {'compras': compras}
    if productos_creados:
        payloads['productos'] = app.productos
    try:
        _persist_payloads(app, payloads)
    except Exception:
        app.compras = compras_snapshot
        app.productos = productos_snapshot
        raise

    ruta = _unique_compra_pdf_path(target_root, proveedor, pedido_codigo)
    try:
        styles = getSampleStyleSheet()
        doc = SimpleDocTemplate(ruta, pagesize=A4)
        story = []
        body_style = ParagraphStyle(
            'CompraPedidoBody',
            parent=styles['Normal'],
            fontName='Helvetica',
            fontSize=9,
            leading=11,
            wordWrap='CJK',
            spaceAfter=0,
            spaceBefore=0,
        )
        head_style = ParagraphStyle(
            'CompraPedidoHead',
            parent=styles['Normal'],
            fontName='Helvetica-Bold',
            fontSize=9,
            leading=11,
            wordWrap='CJK',
            spaceAfter=0,
            spaceBefore=0,
        )

        def _p(txt: Any, style=body_style):
            raw = str(txt or '').replace('\r\n', '\n').replace('\r', '\n')
            raw = '<br/>'.join(escape(part) for part in raw.split('\n'))
            return Paragraph(raw or '&nbsp;', style)

        story.append(Paragraph('<b>Pedido de compra</b>', styles['Title']))
        story.append(Paragraph(f'Proveedor: <b>{escape(proveedor)}</b>', styles['Normal']))
        story.append(Paragraph(f'Pedido: <b>{escape(pedido_codigo)}</b>', styles['Normal']))
        story.append(Paragraph(f'Fecha: {escape(hoy_str())}', styles['Normal']))
        story.append(Spacer(1, 12))

        data = [[_p('Código', head_style), _p('Descripción', head_style), _p('Cantidad', head_style), _p('Obs', head_style)]]
        for it in items:
            data.append([
                _p(it.get('codigo', '')),
                _p(it.get('descripcion', '')),
                _p(it.get('cantidad', '')),
                _p(it.get('obs', '')),
            ])

        tbl = Table(data, colWidths=[85, 255, 60, 120], repeatRows=1)
        tbl.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.whitesmoke),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('GRID', (0, 0), (-1, -1), 0.4, colors.grey),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('LEFTPADDING', (0, 0), (-1, -1), 4),
            ('RIGHTPADDING', (0, 0), (-1, -1), 4),
            ('TOPPADDING', (0, 0), (-1, -1), 4),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ]))
        story.append(tbl)
        doc.build(story)
        try:
            from gv_core_shared_files import register_generated_file
            register_generated_file(
                app,
                file_path=ruta,
                kind='pdf',
                tipo_documento='PEDIDO DE COMPRA',
                tipo_carpeta='PEDIDOS DE COMPRA',
                coleccion_origen='compras',
                entidad=proveedor,
                entidad_tipo='proveedor',
                fecha_documento=hoy_str(),
                numero_documento=str(pedido_codigo or ''),
                usar_entidad=True,
                usar_fecha=True,
                metadata_extra={'items': len(items or []), 'pedido': pedido_codigo},
            )
        except Exception:
            pass
    except Exception:
        try:
            app.compras = compras_snapshot
            app.productos = productos_snapshot
            revert_payloads = {'compras': app.compras}
            if productos_creados:
                revert_payloads['productos'] = app.productos
            _persist_payloads(app, revert_payloads)
        except Exception:
            pass
        raise

    _refresh_ui_domains(app, 'compras', 'productos')
    return {
        'ok': True,
        'ruta': ruta,
        'items': items,
        'proveedor': proveedor,
        'pedido': pedido_codigo,
        'productos_auto_creados': productos_creados,
    }



def _cheque_tercero_write_estado_excel(*, rownum: int, cheque_uid: str = '', estado: str, cedido_a: str = '', fecha_cedido: str = '', cuit_prov: str = '', fecha_estado: str = '') -> tuple[dict[str, Any], dict[str, Any]]:
    # V118S: cheque_uid debe ser parametro explicito.
    # En V118R esta funcion intentaba usar una variable local inexistente y
    # al aplicar estado devolvia: name 'cheque_uid' is not defined.
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque seleccionado.')
    estado = (estado or 'PENDIENTE').strip().upper()
    if estado not in ('PENDIENTE', 'COBRADO', 'RECHAZADO', 'CEDIDO A'):
        estado = 'PENDIENTE'
    if not os.path.exists(ARCHIVO_DB_CHEQUES):
        raise ValueError('No existe CHEQUES.xlsx.')

    try:
        original_row = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
    except Exception:
        original_row = {}

    wb = load_workbook(ARCHIVO_DB_CHEQUES)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    col_estado = _excel_ensure_col(ws, headers, 'ESTADO')
    col_prov = _excel_ensure_col(ws, headers, 'PROVEEDOR')
    col_cuitprov = _excel_ensure_col(ws, headers, 'CUIT PROVEEDOR')
    col_fced = _excel_ensure_col(ws, headers, 'FECHA CEDIDO')
    col_festado = _excel_ensure_col(ws, headers, 'FECHA ESTADO')

    ws.cell(row=rownum, column=col_estado).value = estado
    ws.cell(row=rownum, column=col_festado).value = str(fecha_estado or hoy_str()).strip()
    if estado == 'CEDIDO A':
        ws.cell(row=rownum, column=col_prov).value = str(cedido_a or '').strip()
        ws.cell(row=rownum, column=col_cuitprov).value = str(cuit_prov or '').strip()
        ws.cell(row=rownum, column=col_fced).value = str(fecha_cedido or hoy_str()).strip()
    else:
        ws.cell(row=rownum, column=col_prov).value = ''
        ws.cell(row=rownum, column=col_cuitprov).value = ''
        ws.cell(row=rownum, column=col_fced).value = ''

    _apply_fill_entire_row(ws, rownum, headers, _fill_terceros_por_estado(estado))
    wb.save(ARCHIVO_DB_CHEQUES)

    try:
        updated_row = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
    except Exception:
        updated_row = dict(original_row or {})
        updated_row['ESTADO'] = estado
        updated_row['PROVEEDOR'] = str(cedido_a or '').strip() if estado == 'CEDIDO A' else ''
        updated_row['CUIT PROVEEDOR'] = str(cuit_prov or '').strip() if estado == 'CEDIDO A' else ''
        updated_row['FECHA CEDIDO'] = str(fecha_cedido or hoy_str()).strip() if estado == 'CEDIDO A' else ''
    return original_row, updated_row



def _cheque_tercero_update_runtime_cache(app, updated_row: dict[str, Any] | None, *, rownum: int | None = None) -> None:
    try:
        rownum_val = int(rownum or (updated_row or {}).get('_ROW') or 0)
    except Exception:
        rownum_val = 0
    if rownum_val <= 0:
        return

    cache_key = '_pro16_chk_cache_terceros'
    cache_rows = [dict(r or {}) for r in list(getattr(app, '__dict__', {}).get(cache_key) or [])]
    if not cache_rows:
        return

    normalized = dict(updated_row or {})
    normalized['_ROW'] = rownum_val
    if 'CEDIDO A' not in normalized:
        normalized['CEDIDO A'] = str(normalized.get('PROVEEDOR', '') or '').strip()
    if 'PROVEEDOR' not in normalized and normalized.get('CEDIDO A'):
        normalized['PROVEEDOR'] = str(normalized.get('CEDIDO A', '') or '').strip()
    normalized['ESTADO'] = str(normalized.get('ESTADO', 'PENDIENTE') or 'PENDIENTE').strip().upper()

    changed = False
    patched: list[dict[str, Any]] = []
    for row in cache_rows:
        current = dict(row or {})
        try:
            current_rownum = int(current.get('_ROW', 0) or 0)
        except Exception:
            current_rownum = 0
        if current_rownum == rownum_val:
            patched.append(normalized)
            changed = True
        else:
            patched.append(current)
    if changed:
        try:
            patched.sort(key=lambda r: int(r.get('_ROW', 0) or 0), reverse=True)
        except Exception:
            pass
        app.__dict__[cache_key] = patched
        try:
            status_key = '_pro16_chk_status_terceros'
            status = dict(app.__dict__.get(status_key) or {})
            if status:
                status['ui_warning_text'] = ''
                status['ui_notice_level'] = ''
                status['reason'] = 'runtime-cache-patched'
                status['rows'] = len(patched)
                status['cache_rows'] = len(patched)
                app.__dict__[status_key] = status
        except Exception:
            pass



def svc_cheque_aplicar_estado(app, *, rownum: int = 0, cheque_uid: str = '', estado: str, cedido_a: str = '', fecha_cedido: str = '', cuit_prov: str = '', fecha_estado: str = '') -> dict[str, Any]:
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque seleccionado.')
    try:
        original_row = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
    except Exception:
        original_row = {}
    snapshots = _snapshot_domain_state(app, proveedores=True)
    try:
        _original_row, updated_row = _cheque_tercero_write_estado_excel(
            rownum=rownum,
            cheque_uid=cheque_uid,
            estado=estado,
            cedido_a=cedido_a,
            fecha_cedido=fecha_cedido,
            cuit_prov=cuit_prov,
            fecha_estado=fecha_estado,
        )
        original_row = _original_row or original_row
        _cheque_tercero_update_runtime_cache(app, updated_row, rownum=int(rownum))
        _sincronizar_proveedor_por_cheque_tercero(app, original_row, updated_row)
    except Exception:
        try:
            if original_row:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES, rownum, original_row, propios=False, insert=False)
                _cheque_tercero_update_runtime_cache(app, original_row, rownum=int(rownum))
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov=solo_digitos(str((original_row or {}).get('CUIT PROVEEDOR', '') or '')))
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_estado', detalle=f'row={rownum}')
        raise
    estado_norm = str(estado or '').strip().upper()
    _touch_operational_sync(app, 'cheques', f"estado row={int(rownum)} -> {estado_norm}")
    _refresh_cheques_ui(app)
    return {'ok': True, 'rownum': int(rownum), 'estado': (estado or '').strip().upper(), 'cuit_prov': str(cuit_prov or '').strip()}



def svc_proveedor_usar_cheque_pendiente(app, *, prov_norm: str = '', prov_nombre: str = '', rownum: int = 0, cheque_uid: str = '', fecha: str = '') -> dict[str, Any]:
    prov_norm = solo_digitos(prov_norm)
    proveedor = _buscar_proveedor(app, prov_norm, prov_nombre)
    if not proveedor:
        raise ValueError('No se encontró el proveedor seleccionado.')
    prov_key = str(_prov_key_for_record(proveedor, ensure=True) or '').strip()
    prov_norm = solo_digitos(proveedor.get('cuit', ''))
    prov_nombre = str(proveedor.get('nombre', '') or prov_nombre or '').strip()
    if not prov_key:
        prov_key = prov_norm or prov_nombre
    if not prov_key:
        raise ValueError('No se pudo resolver el proveedor seleccionado.')

    fecha_pago = str(fecha or '').strip() or hoy_str()
    if not parse_fecha_ddmmyyyy(fecha_pago):
        fecha_pago = hoy_str()

    if not os.path.exists(ARCHIVO_DB_CHEQUES):
        raise ValueError('No existe CHEQUES.xlsx.')

    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque pendiente seleccionado.')

    cheque_row = _decorate_cheque_runtime_row(_excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum), rownum=rownum, propios=False)
    estado_actual = str(cheque_row.get('ESTADO', '') or '').strip().upper()
    if estado_actual != 'PENDIENTE':
        raise ValueError(f'El cheque seleccionado no está pendiente. Estado actual: {estado_actual or "(vacío)"}.')

    updated_row = dict(cheque_row or {})
    updated_row['ESTADO'] = 'CEDIDO A'
    updated_row['PROVEEDOR'] = prov_nombre
    updated_row['CUIT PROVEEDOR'] = prov_norm
    updated_row['FECHA CEDIDO'] = fecha_pago

    prov_snapshot = copy.deepcopy(getattr(app, 'provdb', {}) or {})
    prov_payload = copy.deepcopy(prov_snapshot)
    prov_payload.setdefault('_meta', {}).setdefault('next_doc', 1)
    prov_payload.setdefault('_meta', {}).setdefault('next_pago', 1)
    prov_payload.setdefault('proveedores', list(getattr(app, 'proveedores', []) or []))
    prov_payload.setdefault('data', {})

    changed_pago, refresh_prov, pago = _append_proveedor_pago_desde_cheque_tercero(app, prov_payload, updated_row)
    if not changed_pago and not pago:
        raise ValueError('No se pudo registrar el pago del proveedor con el cheque seleccionado.')

    _svc_trace(app, 'proveedor_usar_cheque_pendiente', 'inicio', detalle=f'row={rownum}|prov={prov_key}|monto={safe_float(updated_row.get("MONTO", 0.0)):.2f}')
    try:
        _persist_payloads(app, {'proveedores': prov_payload})
        app.provdb = prov_payload
        _cheque_tercero_write_estado_excel(
            rownum=rownum,
            cheque_uid=cheque_uid,
            estado='CEDIDO A',
            cedido_a=prov_nombre,
            fecha_cedido=fecha_pago,
            cuit_prov=prov_norm,
        )
        _cheque_tercero_update_runtime_cache(app, updated_row, rownum=rownum)
    except Exception:
        try:
            if cheque_row:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES, rownum, cheque_row, propios=False, insert=False)
                _cheque_tercero_update_runtime_cache(app, cheque_row, rownum=rownum)
        except Exception:
            pass
        try:
            app.provdb = prov_snapshot
            _persist_payloads(app, {'proveedores': prov_snapshot})
        except Exception:
            pass
        _svc_trace(app, 'proveedor_usar_cheque_pendiente', 'rollback', detalle=f'row={rownum}|prov={prov_key}')
        raise

    _touch_operational_sync(app, 'proveedores', f'usar_cheque_pendiente prov={prov_key} row={rownum}')
    _touch_operational_sync(app, 'cheques', f'cedido_a prov={prov_key} row={rownum}')
    _refresh_proveedores_ui(app, refresh_prov or prov_key)
    _refresh_cheques_ui(app)
    _svc_trace(app, 'proveedor_usar_cheque_pendiente', 'ok', detalle=f'row={rownum}|prov={prov_key}|ref={str((pago or {}).get("ref", "") or "")}')
    return {
        'ok': True,
        'rownum': rownum,
        'prov_norm': prov_norm,
        'prov_key': prov_key,
        'prov_nombre': prov_nombre,
        'fecha': fecha_pago,
        'estado': 'CEDIDO A',
        'pago': copy.deepcopy(pago or {}),
        'caja_applied': False,
    }


def svc_cheque_modificar(app, *, rownum: int = 0, cheque_uid: str = '', updates: dict[str, Any]) -> dict[str, Any]:
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque seleccionado.')
    updates = dict(updates or {})
    if not os.path.exists(ARCHIVO_DB_CHEQUES):
        raise ValueError('No existe CHEQUES.xlsx.')

    est = (updates.get('ESTADO') or 'PENDIENTE').strip().upper()
    if est not in ('PENDIENTE', 'COBRADO', 'RECHAZADO', 'CEDIDO A'):
        est = 'PENDIENTE'

    try:
        original_row = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
    except Exception:
        original_row = {}

    wb = load_workbook(ARCHIVO_DB_CHEQUES)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    uid_keep = _normalize_cheque_uid((original_row or {}).get(CHEQUE_UID_FIELD) or cheque_uid)
    mapping = {
        'FECHA ENTREGADO': updates.get('FECHA ENTREGADO', ''),
        'TIPO': (updates.get('TIPO') or 'CHEQUE'),
        'NUMERO CHEQUE': updates.get('NUMERO CHEQUE', ''),
        'BANCO': updates.get('BANCO', ''),
        'FECHA EMISION': updates.get('FECHA EMISION', ''),
        'FECHA VENCIMIENTO': updates.get('FECHA VENCIMIENTO', ''),
        'MONTO': updates.get('MONTO', ''),
        'CLIENTE': updates.get('CLIENTE', ''),
        'CUIT': updates.get('CUIT', ''),
        'PROVEEDOR': updates.get('PROVEEDOR', ''),
        'CUIT PROVEEDOR': updates.get('CUIT PROVEEDOR', ''),
        'FECHA CEDIDO': updates.get('FECHA CEDIDO', ''),
        'ESTADO': est,
        CHEQUE_UID_FIELD: uid_keep or new_cheque_uid(propios=False),
    }
    if est != 'CEDIDO A':
        mapping['PROVEEDOR'] = ''
        mapping['CUIT PROVEEDOR'] = ''
        mapping['FECHA CEDIDO'] = ''
    elif not str(mapping['FECHA CEDIDO']).strip():
        mapping['FECHA CEDIDO'] = hoy_str()

    snapshots = _snapshot_domain_state(app, sel_norm=solo_digitos(original_row.get('CUIT', '')), recibos=bool(solo_digitos(original_row.get('CUIT', ''))), resumenes=bool(solo_digitos(original_row.get('CUIT', ''))), proveedores=True)
    try:
        for name, value in mapping.items():
            ws.cell(row=rownum, column=_excel_ensure_col(ws, headers, name)).value = value
        _apply_fill_entire_row(ws, rownum, headers, _fill_terceros_por_estado(est))
        wb.save(ARCHIVO_DB_CHEQUES)
        try:
            updated_row = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
        except Exception:
            updated_row = dict(original_row or {})
            updated_row.update(mapping)
        sync_cliente = _sincronizar_cliente_por_cheque_tercero(app, original_row, updated_row)
        _sincronizar_proveedor_por_cheque_tercero(app, original_row, updated_row)
    except Exception:
        try:
            if original_row:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES, rownum, original_row, propios=False, insert=False)
                _cheque_tercero_update_runtime_cache(app, original_row, rownum=rownum)
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov=solo_digitos(str((original_row or {}).get('CUIT PROVEEDOR', '') or '')), refresh_cliente=solo_digitos(str((original_row or {}).get('CUIT', '') or '')))
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_modificar', detalle=f'row={rownum}')
        raise
    _touch_operational_sync(app, 'cheques', f'modificar row={rownum}')
    _refresh_cheques_ui(app)
    return {'ok': True, 'rownum': rownum, 'estado': est, 'sync_cliente': sync_cliente}


def svc_cheque_borrar(app, *, rownum: int = 0, cheque_uid: str = '') -> dict[str, Any]:
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque seleccionado.')
    if not os.path.exists(ARCHIVO_DB_CHEQUES):
        raise ValueError('No existe CHEQUES.xlsx.')

    try:
        data = _excel_read_row_dict(ARCHIVO_DB_CHEQUES, rownum)
    except Exception:
        data = {}

    cuit_cli = solo_digitos(data.get('CUIT', ''))
    est = (data.get('ESTADO', '') or '').strip().upper()
    prov_cuit = solo_digitos(data.get('CUIT PROVEEDOR', ''))
    prov_nombre = str(data.get('PROVEEDOR', '') or '').strip()
    snapshots = _snapshot_domain_state(app, sel_norm=cuit_cli, recibos=bool(cuit_cli), resumenes=bool(cuit_cli), proveedores=bool(prov_cuit or prov_nombre))
    row_deleted = False
    try:
        num = data.get('NUMERO CHEQUE', '')
        banco = data.get('BANCO', '')
        em = data.get('FECHA EMISION', '')
        vto = data.get('FECHA VENCIMIENTO', '')
        monto = safe_float(data.get('MONTO', '0'))
        if cuit_cli and num and hasattr(app, '_revertir_cliente_por_cheque'):
            app._revertir_cliente_por_cheque(cuit_cli, num, banco, monto, em, vto)
        if est == 'CEDIDO A' and (prov_cuit or prov_nombre) and num and hasattr(app, '_revertir_proveedor_por_cheque'):
            app._revertir_proveedor_por_cheque(prov_cuit, prov_nombre, num, banco, monto)
        wb = load_workbook(ARCHIVO_DB_CHEQUES)
        ws = wb.active
        ws.delete_rows(rownum, 1)
        wb.save(ARCHIVO_DB_CHEQUES)
        row_deleted = True
    except Exception:
        try:
            if row_deleted and data:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES, rownum, data, propios=False, insert=True)
            elif data:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES, rownum, data, propios=False, insert=False)
            _cheque_tercero_update_runtime_cache(app, data, rownum=rownum)
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov=prov_cuit, refresh_cliente=cuit_cli)
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_borrar', detalle=f'row={rownum}')
        raise
    _touch_operational_sync(app, 'cheques', f'borrar row={rownum}')
    _refresh_cheques_ui(app)
    try:
        if hasattr(app, '_rec_cargar_historial'):
            app._rec_cargar_historial()
    except Exception:
        pass
    return {'ok': True, 'rownum': rownum, 'data': data}


def svc_cheque_propio_agregar(app, *, row: dict[str, Any]) -> dict[str, Any]:
    row = dict(row or {})
    os.makedirs(CARPETA_DB_CHEQUES, exist_ok=True)
    if not os.path.exists(ARCHIVO_DB_CHEQUES_PROPIOS):
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = 'CHEQUES_PROPIOS'
        ws2.append(['TIPO', 'FECHA DADO', 'FECHA VTO', 'NUMERO', 'MONTO', 'DESTINATARIO', 'DESTINATARIO_TIPO', 'CUIT PROV', 'ESTADO', CHEQUE_UID_FIELD])
        wb2.save(ARCHIVO_DB_CHEQUES_PROPIOS)

    wb = load_workbook(ARCHIVO_DB_CHEQUES_PROPIOS)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    col_uid = _excel_ensure_col(ws, headers, CHEQUE_UID_FIELD)
    uid = _normalize_cheque_uid(row.get(CHEQUE_UID_FIELD) or row.get('cheque_uid')) or new_cheque_uid(propios=True)
    ws.append([
        row.get('TIPO', ''),
        row.get('FECHA DADO', ''),
        row.get('FECHA VTO', ''),
        row.get('NUMERO', ''),
        row.get('MONTO', ''),
        row.get('DESTINATARIO', ''),
        row.get('DESTINATARIO_TIPO', ''),
        row.get('CUIT PROV', ''),
        row.get('ESTADO', 'ENTREGADO'),
        uid,
    ])
    rownum = ws.max_row
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    _apply_fill_entire_row(ws, rownum, headers, _fill_propios_por_estado(str(row.get('ESTADO', 'ENTREGADO'))))
    wb.save(ARCHIVO_DB_CHEQUES_PROPIOS)

    try:
        if hasattr(app, '_cp_sincronizar_impacto_proveedor'):
            app._cp_sincronizar_impacto_proveedor({}, row)
    except Exception:
        pass
    _touch_operational_sync(app, 'cheques_propios', f'agregar row={rownum}')
    _refresh_cheques_propios_ui(app)
    row = dict(row or {})
    row[CHEQUE_UID_FIELD] = uid
    row['cheque_uid'] = uid
    return {'ok': True, 'rownum': rownum, 'row': row, 'cheque_uid': uid}


def svc_cheque_propio_aplicar_estado(app, *, rownums: list[int] | None = None, cheque_uids: list[str] | None = None, estado: str, fecha_estado: str = '') -> dict[str, Any]:
    if not os.path.exists(ARCHIVO_DB_CHEQUES_PROPIOS):
        raise ValueError('No existe la planilla de cheques propios.')
    estado = (estado or 'ENTREGADO').strip().upper()
    if estado not in ('ENTREGADO', 'USADO', 'PAGADO', 'RECHAZADO'):
        estado = 'ENTREGADO'
    ensure_cheques_workbook_ids(ARCHIVO_DB_CHEQUES_PROPIOS, propios=True)
    rownums = [resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=uid, rownum=0) for uid in (cheque_uids or [])] + [int(x) for x in (rownums or [])]
    rownums = [int(x) for x in rownums if int(x or 0) > 0]
    rows_originales: dict[int, dict[str, Any]] = {}
    for rownum in rownums:
        try:
            rows_originales[rownum] = _excel_read_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum)
        except Exception:
            rows_originales[rownum] = {}
    snapshots = _snapshot_domain_state(app, proveedores=True)
    try:
        wb = load_workbook(ARCHIVO_DB_CHEQUES_PROPIOS)
        ws = wb.active
        headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
        col_estado = _excel_ensure_col(ws, headers, 'ESTADO')
        col_fecha_estado = _excel_ensure_col(ws, headers, 'FECHA ESTADO')
        fill = _fill_propios_por_estado(estado)
        for rownum in rownums:
            ws.cell(row=rownum, column=col_estado).value = estado
            ws.cell(row=rownum, column=col_fecha_estado).value = str(fecha_estado or hoy_str()).strip()
            _apply_fill_entire_row(ws, rownum, headers, fill)
        wb.save(ARCHIVO_DB_CHEQUES_PROPIOS)
        for rownum in rownums:
            actualizado = _excel_read_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum)
            if hasattr(app, '_cp_sincronizar_impacto_proveedor'):
                app._cp_sincronizar_impacto_proveedor(rows_originales.get(rownum, {}), actualizado)
    except Exception:
        try:
            for rownum, original in rows_originales.items():
                if original:
                    _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum, original, propios=True, insert=False)
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov='')
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_cp_estado', detalle=f'cantidad={len(rownums)}')
        raise
    _touch_operational_sync(app, 'cheques_propios', f'estado cantidad={len(rownums)} -> {estado}')
    _refresh_cheques_propios_ui(app)
    return {'ok': True, 'estado': estado, 'cantidad': len(rownums)}


def svc_cheque_propio_modificar(app, *, rownum: int = 0, cheque_uid: str = '', updates: dict[str, Any]) -> dict[str, Any]:
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque seleccionado.')
    updates = dict(updates or {})
    if not os.path.exists(ARCHIVO_DB_CHEQUES_PROPIOS):
        raise ValueError('No existe la planilla de cheques propios.')
    try:
        original = _excel_read_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum)
    except Exception as exc:
        raise RuntimeError(f'No se pudo leer el cheque: {exc}')

    wb = load_workbook(ARCHIVO_DB_CHEQUES_PROPIOS)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    uid_keep = _normalize_cheque_uid((original or {}).get(CHEQUE_UID_FIELD) or cheque_uid)
    mapping = {
        'TIPO': updates.get('TIPO', ''),
        'FECHA DADO': updates.get('FECHA DADO', ''),
        'FECHA VTO': updates.get('FECHA VTO', ''),
        'NUMERO': updates.get('NUMERO', ''),
        'MONTO': updates.get('MONTO', ''),
        'DESTINATARIO': updates.get('DESTINATARIO', ''),
        'DESTINATARIO_TIPO': updates.get('DESTINATARIO_TIPO', ''),
        'CUIT PROV': updates.get('CUIT PROV', ''),
        'ESTADO': updates.get('ESTADO', 'ENTREGADO'),
        CHEQUE_UID_FIELD: uid_keep or new_cheque_uid(propios=True),
    }
    snapshots = _snapshot_domain_state(app, proveedores=True)
    try:
        for name, value in mapping.items():
            ws.cell(row=rownum, column=_excel_ensure_col(ws, headers, name)).value = value
        _apply_fill_entire_row(ws, rownum, headers, _fill_propios_por_estado(str(mapping.get('ESTADO', 'ENTREGADO'))))
        wb.save(ARCHIVO_DB_CHEQUES_PROPIOS)
        if hasattr(app, '_cp_sincronizar_impacto_proveedor'):
            app._cp_sincronizar_impacto_proveedor(original, mapping)
    except Exception:
        try:
            _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum, original, propios=True, insert=False)
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov='')
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_cp_modificar', detalle=f'row={rownum}')
        raise
    _touch_operational_sync(app, 'cheques_propios', f'modificar row={rownum}')
    _refresh_cheques_propios_ui(app)
    return {'ok': True, 'rownum': rownum, 'updates': mapping}


def svc_cheque_propio_borrar(app, *, rownum: int = 0, cheque_uid: str = '') -> dict[str, Any]:
    rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=cheque_uid, rownum=rownum)
    if rownum <= 0:
        raise ValueError('No se pudo identificar el cheque propio seleccionado.')
    if not os.path.exists(ARCHIVO_DB_CHEQUES_PROPIOS):
        raise ValueError('No existe la planilla de cheques propios.')
    try:
        data = _excel_read_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum)
    except Exception:
        data = {}

    snapshots = _snapshot_domain_state(app, proveedores=bool(data))
    row_deleted = False
    try:
        if hasattr(app, '_cp_debe_impactar_proveedor') and app._cp_debe_impactar_proveedor(data) and hasattr(app, '_revertir_proveedor_por_cheque_propio'):
            app._revertir_proveedor_por_cheque_propio(
                str(data.get('CUIT PROV', '')),
                str(data.get('NUMERO', '')),
                safe_float(data.get('MONTO', '0')),
            )
        wb = load_workbook(ARCHIVO_DB_CHEQUES_PROPIOS)
        ws = wb.active
        ws.delete_rows(rownum, 1)
        wb.save(ARCHIVO_DB_CHEQUES_PROPIOS)
        row_deleted = True
    except Exception:
        try:
            if row_deleted and data:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum, data, propios=True, insert=True)
            elif data:
                _excel_upsert_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum, data, propios=True, insert=False)
        except Exception:
            pass
        try:
            _restore_service_snapshots(app, snapshots, refresh_prov='')
        except Exception:
            pass
        _svc_trace(app, 'cheque_atomicidad', 'rollback_cp_borrar', detalle=f'row={rownum}')
        raise
    _touch_operational_sync(app, 'cheques_propios', f'borrar row={rownum}')
    _refresh_cheques_propios_ui(app)
    return {'ok': True, 'rownum': rownum, 'data': data}


# ============================ PRO_15I helpers ============================
_PRO15I_REPORT_DIR_CACHE: dict[tuple[str, ...], str] = {}


def ensure_report_output_dir(base_dir: str | None, *parts: str) -> str:
    """Crea y reutiliza carpetas de reportes de forma segura."""
    base_abs = os.path.abspath(str(base_dir or '').strip() or os.getcwd())
    safe_parts = tuple(str(p or '').strip() for p in parts if str(p or '').strip())
    key = (base_abs,) + safe_parts
    cached = _PRO15I_REPORT_DIR_CACHE.get(key)
    if cached and os.path.isdir(cached):
        return cached
    try:
        target = os.path.join(base_abs, *safe_parts)
        os.makedirs(target, exist_ok=True)
    except Exception:
        target = os.path.join(os.getcwd(), *safe_parts)
        os.makedirs(target, exist_ok=True)
    _PRO15I_REPORT_DIR_CACHE[key] = target
    return target


def export_rows_to_xlsx_fast(filepath: str, headers, rows, *, sheet_title: str = 'Reporte') -> str:
    """Exporta filas a Excel usando write_only para reducir memoria y tiempo."""
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title=(str(sheet_title or 'Reporte')[:31] or 'Reporte'))
    headers_list = list(headers or [])
    if headers_list:
        ws.append(headers_list)
    for row in list(rows or []):
        try:
            ws.append(list(row))
        except Exception:
            try:
                ws.append([str(x) if x is not None else '' for x in list(row)])
            except Exception:
                pass
    wb.save(filepath)
    return filepath
