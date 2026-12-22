from __future__ import annotations

import copy
import json
import os
import time
from datetime import datetime
from typing import Any, Callable
from zipfile import BadZipFile

import pandas as pd
from openpyxl import load_workbook

import gv_core_config as _gv_cfg
from gv_core_services import ensure_cheques_workbook_ids, _decorate_cheque_runtime_row, CHEQUE_UID_FIELD
from gv_core_config import BASE_DIR
from gv_core_shared_files import classify_shared_path

DIAG_DIR = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
DIAG_LOG = os.path.join(DIAG_DIR, 'PRO16_CHEQUES_BLINDAJE_LECTURA.jsonl')
DIAG_TXT = os.path.join(DIAG_DIR, 'PRO16_CHEQUES_BLINDAJE_LECTURA.txt')


KIND_CONFIG = {
    'terceros': {
        'cache_key': '_pro16_chk_cache_terceros',
        'status_key': '_pro16_chk_status_terceros',
        'pending_key': '_pro16_chk_pending_empty_terceros',
        'label': 'CHEQUES.xlsx',
        'reader': '_read_terceros_rows',
        'path_attr': 'ARCHIVO_DB_CHEQUES',
    },
    'propios': {
        'cache_key': '_pro16_chk_cache_propios',
        'status_key': '_pro16_chk_status_propios',
        'pending_key': '_pro16_chk_pending_empty_propios',
        'label': 'CHEQUES_PROPIOS.xlsx',
        'reader': '_read_propios_rows',
        'path_attr': 'ARCHIVO_DB_CHEQUES_PROPIOS',
    },
}


def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _ensure_diag_files() -> None:
    os.makedirs(DIAG_DIR, exist_ok=True)
    if not os.path.exists(DIAG_TXT):
        with open(DIAG_TXT, 'w', encoding='utf-8') as fh:
            fh.write(
                'PRO_16 CHEQUES PASO 1A - Blindaje de lectura\n'
                'Objetivo: evitar vaciado visual por fallas momentáneas de lectura en CHEQUES.xlsx / CHEQUES_PROPIOS.xlsx.\n\n'
                'Reglas:\n'
                '- se mantiene la última lectura válida si hay error momentáneo o vacío sospechoso\n'
                '- un vacío se acepta recién al confirmarse 2 lecturas consecutivas con la misma firma\n'
                '- se registra diagnóstico técnico con ruta, motivo y uso de snapshot\n'
            )


def _append_log(event: dict[str, Any]) -> None:
    try:
        _ensure_diag_files()
        payload = dict(event or {})
        payload.setdefault('timestamp', _now_iso())
        with open(DIAG_LOG, 'a', encoding='utf-8') as fh:
            fh.write(json.dumps(payload, ensure_ascii=False) + '\n')
    except Exception:
        pass


def _file_signature(path: str) -> dict[str, Any]:
    try:
        st = os.stat(path)
        return {
            'exists': True,
            'mtime_ns': int(getattr(st, 'st_mtime_ns', int(st.st_mtime * 1_000_000_000))),
            'size': int(st.st_size),
        }
    except Exception:
        return {'exists': False, 'mtime_ns': 0, 'size': 0}


def _runtime_path(kind: str) -> str:
    cfg = KIND_CONFIG[kind]
    path_attr = str(cfg.get('path_attr') or '').strip()
    path = str(getattr(_gv_cfg, path_attr, '') or '').strip()
    return path


def _copy_rows(rows: list[dict] | None) -> list[dict]:
    return [dict(r or {}) for r in (rows or [])]


def _read_terceros_rows(path: str) -> list[dict]:
    if not os.path.exists(path):
        return []
    last_error: Exception | None = None
    try:
        ensure_cheques_workbook_ids(path, propios=False)
        df = pd.read_excel(path)
        cols = {str(c).strip().upper(): c for c in df.columns}

        def get(col: str):
            return df[cols[col]].fillna('').astype(str) if col in cols else [''] * len(df)

        out: list[dict] = []
        for i in range(len(df)):
            row = {
                'FECHA ENTREGADO': str(get('FECHA ENTREGADO')[i]).strip(),
                'TIPO': (str(get('TIPO')[i]).strip().upper() if 'TIPO' in cols else 'CHEQUE'),
                'NUMERO CHEQUE': str(get('NUMERO CHEQUE')[i]).strip(),
                'BANCO': str(get('BANCO')[i]).strip(),
                'FECHA EMISION': str(get('FECHA EMISION')[i]).strip(),
                'FECHA VENCIMIENTO': str(get('FECHA VENCIMIENTO')[i]).strip(),
                'MONTO': str(get('MONTO')[i]).strip(),
                'CLIENTE': str(get('CLIENTE')[i]).strip(),
                'CUIT': str(get('CUIT')[i]).strip(),
                'ESTADO': str(get('ESTADO')[i]).strip().upper() if 'ESTADO' in cols else 'PENDIENTE',
                CHEQUE_UID_FIELD: str(get(CHEQUE_UID_FIELD)[i]).strip() if CHEQUE_UID_FIELD in cols else '',
                '_ROW': i + 2,
            }
            row['CEDIDO A'] = str(get('PROVEEDOR')[i]).strip() if 'PROVEEDOR' in cols else ''
            row['FECHA CEDIDO'] = str(get('FECHA CEDIDO')[i]).strip() if 'FECHA CEDIDO' in cols else ''
            out.append(_decorate_cheque_runtime_row(row, rownum=i + 2, propios=False))
        return sorted(out, key=lambda r: int(r.get('_ROW', 0) or 0), reverse=True)
    except Exception as exc:
        last_error = exc

    try:
        ensure_cheques_workbook_ids(path, propios=False)
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
        out: list[dict] = []
        for r in range(2, ws.max_row + 1):
            row: dict[str, Any] = {}
            for i, h in enumerate(headers, start=1):
                if not h:
                    continue
                row[h] = str(ws.cell(row=r, column=i).value or '').strip()
            row['CEDIDO A'] = row.get('PROVEEDOR', row.get('CEDIDO A', ''))
            row['FECHA CEDIDO'] = row.get('FECHA CEDIDO', '')
            row.setdefault('ESTADO', 'PENDIENTE')
            out.append(_decorate_cheque_runtime_row(row, rownum=r, propios=False))
        return sorted(out, key=lambda r: int(r.get('_ROW', 0) or 0), reverse=True)
    except Exception as exc:
        if last_error is not None:
            raise last_error
        raise exc


def _read_propios_rows(path: str) -> list[dict]:
    if not os.path.exists(path):
        return []
    last_error: Exception | None = None
    try:
        ensure_cheques_workbook_ids(path, propios=True)
        df = pd.read_excel(path)
        cols = {str(c).strip().upper(): c for c in df.columns}

        def get(col: str):
            return df[cols[col]].fillna('').astype(str) if col in cols else [''] * len(df)

        out: list[dict] = []
        for i in range(len(df)):
            out.append(_decorate_cheque_runtime_row({
                'TIPO': str(get('TIPO')[i]).strip(),
                'FECHA DADO': str(get('FECHA DADO')[i]).strip(),
                'FECHA VTO': str(get('FECHA VTO')[i]).strip(),
                'NUMERO': str(get('NUMERO')[i]).strip(),
                'MONTO': str(get('MONTO')[i]).strip(),
                'DESTINATARIO': str(get('DESTINATARIO')[i]).strip(),
                'DESTINATARIO_TIPO': str(get('DESTINATARIO_TIPO')[i]).strip(),
                'CUIT PROV': str(get('CUIT PROV')[i]).strip(),
                'ESTADO': (str(get('ESTADO')[i]).strip() or 'ENTREGADO').upper(),
                CHEQUE_UID_FIELD: str(get(CHEQUE_UID_FIELD)[i]).strip() if CHEQUE_UID_FIELD in cols else '',
                '_ROW': i + 2,
            }, rownum=i + 2, propios=True))
        return out
    except Exception as exc:
        last_error = exc

    try:
        ensure_cheques_workbook_ids(path, propios=True)
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
        out: list[dict] = []
        for r in range(2, ws.max_row + 1):
            row = {h: str(ws.cell(row=r, column=i + 1).value or '').strip() for i, h in enumerate(headers) if h}
            row.setdefault('ESTADO', 'ENTREGADO')
            out.append(_decorate_cheque_runtime_row(row, rownum=r, propios=True))
        return out
    except Exception as exc:
        if last_error is not None:
            raise last_error
        raise exc




def _kind_notice_label(kind: str) -> str:
    return 'Cheques' if kind == 'terceros' else 'Cheques propios'


def _warning_text(kind: str) -> str:
    label = _kind_notice_label(kind)
    return f'No se pudo refrescar {label}; se mantiene la última vista válida.'


def _error_is_temporary_inaccessible(exc: Exception | None) -> bool:
    if exc is None:
        return False
    if isinstance(exc, (PermissionError, BadZipFile)):
        return True
    msg = str(exc or '').strip().lower()
    if not msg:
        return False
    tokens = (
        'permission denied',
        'permiso denegado',
        'being used by another process',
        'used by another process',
        'sharing violation',
        'process cannot access the file',
        'archivo está siendo utilizado',
        'archivo en uso',
        'file is not a zip file',
        'badzipfile',
        'truncated file header',
        'central directory',
        'temporarily unavailable',
    )
    return any(tok in msg for tok in tokens)


def _status_for_ui(status: dict[str, Any] | None) -> dict[str, Any]:
    data = dict(status or {})
    data['ui_warning_text'] = str(data.get('ui_warning_text') or '').strip()
    data['ui_notice_level'] = str(data.get('ui_notice_level') or '').strip()
    return data


def _set_status(app, kind: str, **status: Any) -> None:
    cfg = KIND_CONFIG[kind]
    prev = dict(app.__dict__.get(cfg['status_key']) or {})
    payload = {
        'kind': kind,
        'label': cfg['label'],
        'path': _runtime_path(kind),
        'timestamp': _now_iso(),
        'last_valid_at': prev.get('last_valid_at', ''),
        'last_valid_path': prev.get('last_valid_path', ''),
        'last_valid_rows': prev.get('last_valid_rows', 0),
        'last_valid_signature': prev.get('last_valid_signature', {}),
    }
    payload.update(status)
    payload = _status_for_ui(payload)
    app.__dict__[cfg['status_key']] = payload


def _accept_empty_after_confirmation(app, kind: str, signature: dict[str, Any], *, reason: str) -> bool:
    cfg = KIND_CONFIG[kind]
    pending = dict(app.__dict__.get(cfg['pending_key']) or {})
    if pending.get('signature') == signature:
        count = int(pending.get('count', 0)) + 1
    else:
        count = 1
    pending = {'signature': signature, 'count': count, 'reason': reason, 'updated_at': _now_iso()}
    app.__dict__[cfg['pending_key']] = pending
    return count >= 2


def _clear_pending_empty(app, kind: str) -> None:
    cfg = KIND_CONFIG[kind]
    app.__dict__[cfg['pending_key']] = {}


def _safe_load_rows(app, kind: str) -> list[dict]:
    cfg = KIND_CONFIG[kind]
    path = _runtime_path(kind)
    reader: Callable[[str], list[dict]] = globals()[cfg['reader']]
    cache_rows = _copy_rows(app.__dict__.get(cfg['cache_key']) or [])
    signature = _file_signature(path)
    status = dict(app.__dict__.get(cfg['status_key']) or {})
    cached_signature = dict(status.get('last_valid_signature') or {})
    cached_path = str(status.get('last_valid_path') or '').strip()
    cache_initialized = (cfg['cache_key'] in app.__dict__) or ('last_valid_rows' in status)
    if cache_initialized and cached_path == path and cached_signature == signature:
        _clear_pending_empty(app, kind)
        _set_status(
            app,
            kind,
            ok=True,
            using_snapshot=False,
            reason='cache-hit',
            rows=len(cache_rows),
            cache_rows=len(cache_rows),
            signature=signature,
            attempt=0,
            last_valid_at=status.get('last_valid_at', ''),
            last_valid_path=path,
            last_valid_rows=int(status.get('last_valid_rows', len(cache_rows)) or 0),
            last_valid_signature=signature,
            ui_warning_text='',
            ui_notice_level='',
        )
        return cache_rows
    attempts = 3
    last_error: Exception | None = None

    for attempt in range(1, attempts + 1):
        try:
            rows = reader(path)
            rows = _copy_rows(rows)
            signature = _file_signature(path)
            if rows:
                app.__dict__[cfg['cache_key']] = _copy_rows(rows)
                _clear_pending_empty(app, kind)
                _set_status(app, kind, ok=True, using_snapshot=False, reason='ok', rows=len(rows), cache_rows=len(rows), signature=signature, attempt=attempt, last_valid_at=_now_iso(), last_valid_path=path, last_valid_rows=len(rows), last_valid_signature=signature, ui_warning_text='', ui_notice_level='')
                return rows

            if not cache_rows:
                _clear_pending_empty(app, kind)
                app.__dict__[cfg['cache_key']] = []
                _set_status(app, kind, ok=True, using_snapshot=False, reason='ok-empty', rows=0, cache_rows=0, signature=signature, attempt=attempt, last_valid_at=_now_iso(), last_valid_path=path, last_valid_rows=0, last_valid_signature=signature, ui_warning_text='', ui_notice_level='')
                return []

            confirmed = _accept_empty_after_confirmation(app, kind, signature, reason='empty-read')
            if confirmed:
                app.__dict__[cfg['cache_key']] = []
                _set_status(app, kind, ok=True, using_snapshot=False, reason='confirmed-empty', rows=0, cache_rows=0, signature=signature, attempt=attempt, last_valid_at=_now_iso(), last_valid_path=path, last_valid_rows=0, last_valid_signature=signature, ui_warning_text='', ui_notice_level='')
                _append_log({
                    'event': 'cheques_empty_confirmed',
                    'kind': kind,
                    'path': path,
                    'rows_cache_prev': len(cache_rows),
                    'signature': signature,
                })
                return []

            if attempt < attempts:
                time.sleep(0.15)
                continue

            _set_status(app, kind, ok=False, using_snapshot=True, reason='empty-suspect', rows=len(cache_rows), cache_rows=len(cache_rows), signature=signature, attempt=attempt, ui_warning_text=_warning_text(kind), ui_notice_level='warning')
            _append_log({
                'event': 'cheques_snapshot_kept',
                'kind': kind,
                'path': path,
                'motivo': 'empty-suspect',
                'rows_cache': len(cache_rows),
                'signature': signature,
            })
            return cache_rows
        except Exception as exc:
            last_error = exc
            if attempt < attempts:
                time.sleep(0.15)
                continue

    if cache_rows:
        signature = _file_signature(path)
        confirmed = _accept_empty_after_confirmation(app, kind, signature, reason='read-error')
        if confirmed and not signature.get('exists'):
            app.__dict__[cfg['cache_key']] = []
            _set_status(app, kind, ok=False, using_snapshot=False, reason='confirmed-missing', rows=0, cache_rows=0, signature=signature, error=repr(last_error), ui_warning_text='', ui_notice_level='')
            _append_log({
                'event': 'cheques_missing_confirmed',
                'kind': kind,
                'path': path,
                'signature': signature,
                'error': repr(last_error),
            })
            return []
        _set_status(app, kind, ok=False, using_snapshot=True, reason='read-error', rows=len(cache_rows), cache_rows=len(cache_rows), signature=signature, error=repr(last_error), temporary_inaccessible=_error_is_temporary_inaccessible(last_error), ui_warning_text=_warning_text(kind), ui_notice_level='warning')
        _append_log({
            'event': 'cheques_snapshot_kept',
            'kind': kind,
            'path': path,
            'motivo': 'read-error',
            'rows_cache': len(cache_rows),
            'signature': signature,
            'error': repr(last_error),
        })
        return cache_rows

    _clear_pending_empty(app, kind)
    _set_status(app, kind, ok=False, using_snapshot=False, reason='read-error-no-cache', rows=0, cache_rows=0, signature=signature, error=repr(last_error), temporary_inaccessible=_error_is_temporary_inaccessible(last_error), ui_warning_text='', ui_notice_level='')
    _append_log({
        'event': 'cheques_read_failed_no_cache',
        'kind': kind,
        'path': path,
        'signature': signature,
        'error': repr(last_error),
    })
    return []


def _load_cheques_rows_blindado(self) -> list[dict]:
    return _safe_load_rows(self, 'terceros')


def _load_cheques_propios_rows_blindado(self) -> list[dict]:
    return _safe_load_rows(self, 'propios')




def _cheques_blindaje_status(self, kind: str = 'terceros') -> dict[str, Any]:
    cfg = KIND_CONFIG.get(kind) or KIND_CONFIG['terceros']
    return dict(self.__dict__.get(cfg['status_key']) or {})


def _cheques_blindaje_banner_payload(self, kind: str = 'terceros') -> dict[str, str]:
    status = _cheques_blindaje_status(self, kind)
    msg = str(status.get('ui_warning_text') or '').strip()
    level = str(status.get('ui_notice_level') or '').strip()
    if not msg:
        return {'text': '', 'level': ''}
    reason = str(status.get('reason') or '').strip()
    detail = ''
    if reason == 'read-error':
        if status.get('temporary_inaccessible'):
            detail = ' Archivo temporalmente inaccesible.'
        elif status.get('error'):
            detail = ' Error de lectura momentáneo.'
    elif reason == 'empty-suspect':
        detail = ' Se detectó una lectura vacía sospechosa.'
    return {'text': (msg + detail).strip(), 'level': level or 'warning'}


def _cheques_blindaje_sync_banner(self, kind: str = 'terceros') -> None:
    payload = _cheques_blindaje_banner_payload(self, kind)
    if kind == 'terceros':
        var = getattr(self, 'chk_blindaje_var', None)
        lbl = getattr(self, 'chk_blindaje_label', None)
    else:
        var = getattr(self, 'cp_blindaje_var', None)
        lbl = getattr(self, 'cp_blindaje_label', None)
    if var is not None:
        try:
            var.set(payload.get('text', ''))
        except Exception:
            pass
    if lbl is not None:
        try:
            fg = '#8a5a00' if payload.get('level') == 'warning' and payload.get('text') else '#666666'
            lbl.configure(fg=fg)
        except Exception:
            pass



def _cheques_origen_diag(self, kind: str = 'terceros') -> dict[str, Any]:
    cfg = KIND_CONFIG.get(kind) or KIND_CONFIG['terceros']
    status = dict(self.__dict__.get(cfg['status_key']) or {})
    path = str(status.get('path') or _runtime_path(kind) or '').strip()
    local_path = os.path.join(BASE_DIR, 'CHEQUES', cfg['label'])
    folder = os.path.dirname(path) if path else ''
    path_info = classify_shared_path(folder)
    access_ok = False
    access_state = 'SIN ACCESO'
    access_error = ''
    if path and os.path.exists(path):
        try:
            with open(path, 'rb') as fh:
                fh.read(1)
            access_ok = True
            access_state = 'OK'
        except Exception as exc:
            access_error = f'{type(exc).__name__}: {exc}'
            access_state = 'ERROR DE ACCESO'
    elif path:
        access_state = 'NO EXISTE'

    config_shared_enabled = False
    effective_shared_enabled = bool(path and os.path.normcase(os.path.normpath(path)) != os.path.normcase(os.path.normpath(local_path)))
    shared_info: dict[str, Any] = {}
    getter = getattr(self, '_pro14d_fix_v110d_operational_shared_cheques_paths', None)
    if callable(getter):
        try:
            shared_info = dict(getter() or {})
            config_shared_enabled = bool(shared_info.get('config_shared_enabled'))
            effective_shared_enabled = bool(shared_info.get('shared_enabled'))
        except Exception:
            shared_info = {}

    local_shadow_exists = bool(local_path and os.path.normcase(os.path.normpath(local_path)) != os.path.normcase(os.path.normpath(path)) and os.path.exists(local_path))
    warnings: list[str] = []
    if config_shared_enabled and not effective_shared_enabled:
        warnings.append('La configuración compartida está activa pero Cheques quedó apuntando a ruta local.')
    if path_info.get('is_local'):
        warnings.append('La ruta actual parece local a esta PC.')
    if not access_ok:
        warnings.append('La ruta actual no respondió correctamente.')
    if local_shadow_exists:
        warnings.append('También existe un archivo local con el mismo nombre; puede generar confusión visual.')

    mode_label = 'COMPARTIDA' if effective_shared_enabled else 'LOCAL'
    last_valid_at = str(status.get('last_valid_at') or '').strip()
    return {
        'kind': kind,
        'path': path,
        'folder': folder,
        'path_info': path_info,
        'access_ok': access_ok,
        'access_state': access_state,
        'access_error': access_error,
        'mode_label': mode_label,
        'config_shared_enabled': config_shared_enabled,
        'effective_shared_enabled': effective_shared_enabled,
        'local_path': local_path,
        'local_shadow_exists': local_shadow_exists,
        'warnings': warnings,
        'last_valid_at': last_valid_at,
        'last_valid_rows': int(status.get('last_valid_rows', 0) or 0),
        'last_valid_path': str(status.get('last_valid_path') or '').strip(),
    }



def _cheques_origen_banner_payload(self, kind: str = 'terceros') -> dict[str, str]:
    diag = _cheques_origen_diag(self, kind)
    path = str(diag.get('path') or '').strip() or '(sin ruta)'
    last_valid_at = str(diag.get('last_valid_at') or '').strip() or 'sin lectura correcta registrada'
    if str(diag.get('last_valid_at') or '').strip():
        last_valid_at = f"{last_valid_at} ({int(diag.get('last_valid_rows', 0) or 0)} filas)"
    text = f"Origen actual: {diag.get('mode_label', 'LOCAL')} | Ruta: {path} | Acceso: {diag.get('access_state', 'SIN ACCESO')} | Última lectura correcta: {last_valid_at}"
    level = 'info'
    if diag.get('warnings'):
        text += ' | ' + ' '.join(str(x).strip() for x in diag.get('warnings') if str(x).strip())
        level = 'warning'
    return {'text': text.strip(), 'level': level}



def _cheques_origen_sync_banner(self, kind: str = 'terceros') -> None:
    payload = _cheques_origen_banner_payload(self, kind)
    if kind == 'terceros':
        var = getattr(self, 'chk_origen_var', None)
        lbl = getattr(self, 'chk_origen_label', None)
    else:
        var = getattr(self, 'cp_origen_var', None)
        lbl = getattr(self, 'cp_origen_label', None)
    if var is not None:
        try:
            var.set(payload.get('text', ''))
        except Exception:
            pass
    if lbl is not None:
        try:
            fg = '#8a5a00' if payload.get('level') == 'warning' else '#666666'
            lbl.configure(fg=fg)
        except Exception:
            pass



def bind_cheques_blindaje_methods(cls) -> None:
    _ensure_diag_files()
    cls._load_cheques_rows = _load_cheques_rows_blindado
    cls._load_cheques_propios_rows = _load_cheques_propios_rows_blindado
    cls._cheques_blindaje_status = _cheques_blindaje_status
    cls._cheques_blindaje_banner_payload = _cheques_blindaje_banner_payload
    cls._cheques_blindaje_sync_banner = _cheques_blindaje_sync_banner
    cls._cheques_origen_diag = _cheques_origen_diag
    cls._cheques_origen_banner_payload = _cheques_origen_banner_payload
    cls._cheques_origen_sync_banner = _cheques_origen_sync_banner
