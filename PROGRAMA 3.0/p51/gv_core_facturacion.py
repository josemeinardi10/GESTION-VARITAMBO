# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import subprocess
import re
import traceback
import threading
import time
from queue import Queue, Empty
from collections import defaultdict
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime, timedelta, timezone
import tkinter as tk
from tkinter import ttk, messagebox

import requests
import urllib3
from requests.adapters import HTTPAdapter
from urllib3.util.ssl_ import create_urllib3_context
from openpyxl import Workbook

from gv_core_config import (
    APP_DIR, BASE_DIR, ARCHIVO_AFIP_CFG, ARCHIVO_FACTURAS, CARPETA_FACTURAS, CARPETA_FACTURAS_CF,
    AFIP_CONDICIONES_VENTA_VALUES, AFIP_TIPOS_COMPROBANTE_RI_VALUES,
    AFIP_TIPO_CBTE_BY_CODE, AFIP_TIPO_CBTE_BY_DESC,
    AFIP_UNIDADES_MEDIDA_VALUES, AFIP_UNIDADES_MEDIDA_BY_CODE,
    EMPRESA_NOMBRE, EMPRESA_LINEAS, EMPRESA_CUIT, EMPRESA_INGRESOS_BRUTOS,
    EMPRESA_INICIO_ACTIVIDADES, LOGO_ARCHIVO,
    ruta_recurso, afip_cbte_tipo_num, afip_um_parse,
)
from gv_core_logs import log_event, log_exception

from gv_core_services import svc_cierre_comercial, svc_factura_guardar
from gv_core_fiscal import _cli_key_for_record

from gv_core_utils import (
    abrir_archivo, resolver_ruta_archivo_generado, fmt_money_es, hoy_str, hoy_ymd, parse_fecha_ddmmyyyy,
    safe_float, sanitize_name, save_json, load_json, solo_digitos,
    carpeta_mes_anio_desde_fecha_str,
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


def _fac_empresa_lineas_pdf(lineas=None, cuit=None, incluir_cuit=True):
    """Normaliza datos del emisor para PDFs: domicilio oficial y CUIT una sola vez."""
    base = list(EMPRESA_LINEAS if lineas is None else (lineas or []))
    cuit_txt = str(cuit or EMPRESA_CUIT or '').strip()
    out = []
    cuit_presente = False
    for ln in base:
        txt = str(ln or '').strip()
        if not txt:
            continue
        etiqueta = txt.split(':', 1)[0].strip().upper().replace('Ó', 'O')
        if etiqueta == 'DIRECCION':
            txt = 'Dirección: Mitre 143, Las Varillas; Córdoba'
        if etiqueta == 'CUIT':
            if cuit_presente:
                continue
            cuit_presente = True
        out.append(txt)
    if incluir_cuit and cuit_txt and not cuit_presente:
        out.append(f'CUIT: {cuit_txt}')
    return out


class TLSAdapter(HTTPAdapter):
    """Requests adapter that allows using a custom SSLContext."""
    def __init__(self, ssl_context=None, **kwargs):
        self._ssl_context = ssl_context
        super().__init__(**kwargs)

    def init_poolmanager(self, connections, maxsize, block=False, **pool_kwargs):
        if self._ssl_context is not None:
            pool_kwargs["ssl_context"] = self._ssl_context
        return super().init_poolmanager(connections, maxsize, block=block, **pool_kwargs)

    def proxy_manager_for(self, proxy, **proxy_kwargs):
        if self._ssl_context is not None:
            proxy_kwargs["ssl_context"] = self._ssl_context
        return super().proxy_manager_for(proxy, **proxy_kwargs)


def _afip_iva_id(self, iva_pct: float) -> int:
    """Convierte porcentaje de IVA (p.ej. 21.0) al Id de AFIP para AlicIva."""
    try:
        v = float(iva_pct)
    except Exception:
        v = 0.0
    # Mapa AFIP (WSFEv1): 3=0%, 4=10.5%, 5=21%, 6=27%, 8=5%, 9=2.5%
    if abs(v - 21.0) < 1e-6:
        return 5
    if abs(v - 10.5) < 1e-6:
        return 4
    if abs(v - 27.0) < 1e-6:
        return 6
    if abs(v - 0.0) < 1e-6:
        return 3
    if abs(v - 5.0) < 1e-6:
        return 8
    if abs(v - 2.5) < 1e-6:
        return 9
    return 5

def _afip_cond_iva_receptor_id(self, cli: dict) -> int:
    """Condición Frente al IVA del receptor (CondicionIVAReceptorId).

    Según manual WSFEv1 v4: 1=RI, 4=Exento, 5=Consumidor Final, 6=Monotributo, 7=No categorizado, etc.
    Por defecto devuelve 5 (Consumidor Final) para evitar rechazos por falta de dato.
    """
    try:
        if self._fact_is_cf(cli):
            return 5
    except Exception:
        pass

    cond = ""
    try:
        cond = str((cli or {}).get("cond_iva", "") or "").strip().lower()
    except Exception:
        cond = ""

    if "responsable" in cond and ("inscrip" in cond or "inscrito" in cond):
        return 1
    if "exento" in cond:
        return 4
    if "monotrib" in cond:
        return 6
    if "no categ" in cond or "no-categ" in cond or "no_categ" in cond:
        return 7
    if "consumidor" in cond and "final" in cond:
        return 5
    return 5

def _save_facturas(self):
    return self._repo_save_facturas(self.facturas)

def _fact_next_num(self) -> int:
    self.facturas.setdefault("_meta", {}).setdefault("next_num", 1)
    n = int(self.facturas["_meta"]["next_num"])
    self.facturas["_meta"]["next_num"] = n + 1
    return n

def _fact_is_cf(self, cli: dict) -> bool:
    if not isinstance(cli, dict) or not cli:
        return True
    nombre = str(cli.get("nombre", "") or "").strip().upper()
    if not nombre:
        return True
    if nombre.startswith("CONSUMIDOR FINAL"):
        return True
    cuit = solo_digitos(cli.get("cuit", ""))
    if cuit == "0" and nombre.startswith("CONSUMIDOR"):
        return True
    return False

def _fact_cliente_storage_key(self, cli: dict | None, ensure: bool = False) -> str:
    row = cli if isinstance(cli, dict) else {}
    if self._fact_is_cf(row):
        return '__CF__'
    key = ''
    try:
        key = str(_cli_key_for_record(row, ensure=ensure) or '').strip()
    except Exception:
        key = ''
    if key:
        return key
    nombre = str(row.get('nombre', '') or '').strip()
    if nombre:
        return f"NOMBRE::{nombre.casefold()}"
    return ''

def _fac_rows_for_cliente(self, cli: dict | None) -> list:
    data = getattr(self, 'facturas', {}) or {}
    if self._fact_is_cf(cli or {}):
        return list(data.get('consumidor_final', []) or [])
    key = self._fact_cliente_storage_key(cli or {}, ensure=False)
    rows = []
    try:
        rows = list(((data.get('clientes', {}) or {}).get(key, []) or [])) if key else []
    except Exception:
        rows = []
    if rows:
        return rows
    # Compatibilidad: facturas viejas que quedaron mal en consumidor_final para clientes sin CUIT.
    nombre = str((cli or {}).get('nombre', '') or '').strip().casefold()
    if nombre:
        legacy = []
        for rec in list(data.get('consumidor_final', []) or []):
            try:
                if str(rec.get('cliente', '') or '').strip().casefold() == nombre:
                    legacy.append(rec)
            except Exception:
                pass
        if legacy:
            return legacy
    return []

def _fac_tipo_codigo(tipo_desc: str) -> int:
    try:
        return int(afip_cbte_tipo_num(tipo_desc))
    except Exception:
        return 0


def _fac_iter_all_records(self):
    src = getattr(self, 'facturas', {}) or {}
    if isinstance(src, dict):
        for rec in list(src.get('consumidor_final', []) or []):
            if isinstance(rec, dict):
                yield rec
        cli_map = src.get('clientes', {}) or {}
        if isinstance(cli_map, dict):
            for rows in cli_map.values():
                for rec in list(rows or []):
                    if isinstance(rec, dict):
                        yield rec


def _fac_talonarios_cfg(self) -> list[dict]:
    cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else {}
    raw = cfg.get('talonarios')
    items: list[dict] = []
    if isinstance(raw, list):
        for idx, row in enumerate(raw, 1):
            if not isinstance(row, dict):
                continue
            try:
                pto = int(solo_digitos(str(row.get('pto_vta', '0'))) or 0)
            except Exception:
                pto = 0
            if pto <= 0:
                continue
            tipos = row.get('tipos') or []
            if not isinstance(tipos, list):
                tipos = [tipos]
            nombre = str(row.get('nombre', '') or '').strip() or f'Talonario PV {pto:04d}'
            items.append({
                'id': str(row.get('id', '') or f'PV{pto:04d}'),
                'nombre': nombre,
                'pto_vta': pto,
                'tipos': [str(x or '').strip() for x in tipos if str(x or '').strip()],
                'habilitado': bool(row.get('habilitado', True)),
            })
    if not items:
        try:
            pto = int(cfg.get('pto_vta', 1) or 1)
        except Exception:
            pto = 1
        items = [{
            'id': f'PV{pto:04d}',
            'nombre': f'Talonario PV {pto:04d}',
            'pto_vta': pto,
            'tipos': [],
            'habilitado': True,
        }]
    return [t for t in items if t.get('habilitado', True)] or items


def _fac_talonario_admite_tipo(talonario: dict, tipo_desc: str) -> bool:
    tipos = list((talonario or {}).get('tipos') or [])
    if not tipos:
        return True
    tipo_norm = str(tipo_desc or '').strip().lower()
    tipo_cod = _fac_tipo_codigo(tipo_desc)
    letra = ''
    if tipo_norm.endswith(' a'):
        letra = 'a'
    elif tipo_norm.endswith(' b'):
        letra = 'b'
    elif tipo_norm.endswith(' c'):
        letra = 'c'
    elif tipo_norm.endswith(' m'):
        letra = 'm'
    for raw in tipos:
        txt = str(raw or '').strip().lower()
        if not txt:
            continue
        if txt == tipo_norm or txt in tipo_norm or tipo_norm in txt:
            return True
        if txt.isdigit() and int(txt) == tipo_cod:
            return True
        if letra and txt in (letra, f'factura {letra}', f'nota de crédito {letra}', f'nota de debito {letra}', f'nota de débito {letra}'):
            return True
    return False


def _fac_talonario_display(talonario: dict) -> str:
    pto = int((talonario or {}).get('pto_vta', 0) or 0)
    nombre = str((talonario or {}).get('nombre', '') or f'Talonario PV {pto:04d}').strip()
    return f"{nombre} | PV {pto:04d}"


def _fac_talonarios_para_tipo(self, tipo_desc: str) -> list[dict]:
    return [t for t in self._fac_talonarios_cfg() if _fac_talonario_admite_tipo(t, tipo_desc)]


def _fac_get_talonario_actual(self) -> dict | None:
    mapa = getattr(self, '_fac_talonario_map', {}) or {}
    value = ''
    try:
        value = str(self.fac_talonario_var.get() or '').strip()
    except Exception:
        value = ''
    tal = mapa.get(value)
    if tal:
        return tal
    items = self._fac_talonarios_para_tipo(getattr(self, 'fac_tipo_var', None).get() if hasattr(self, 'fac_tipo_var') else '')
    return items[0] if items else None


def _fac_get_pto_vta_actual(self) -> int:
    tal = self._fac_get_talonario_actual()
    if tal:
        try:
            return int(tal.get('pto_vta', 0) or 0)
        except Exception:
            pass
    cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else {}
    try:
        return int(cfg.get('pto_vta', 0) or 0)
    except Exception:
        return 0


def _fac_next_local_nro(self, *, pto_vta: int, tipo_desc: str) -> int:
    tipo_cod = _fac_tipo_codigo(tipo_desc)
    ultimo = 0
    for rec in _fac_iter_all_records(self):
        try:
            tipo_r = _fac_tipo_codigo(rec.get('tipo', ''))
            pv_r = int(solo_digitos(str(rec.get('pto_vta', '0'))) or 0)
            nro_r = int(solo_digitos(str(rec.get('nro', '0'))) or 0)
        except Exception:
            continue
        if tipo_r == tipo_cod and pv_r == int(pto_vta or 0) and nro_r > ultimo:
            ultimo = nro_r
    return ultimo + 1 if ultimo > 0 else 1


def _fac_refresh_num_preview(self, *_):
    if not hasattr(self, 'fac_num_preview_var'):
        return
    try:
        tipo = self.fac_tipo_var.get()
    except Exception:
        tipo = ''
    pto = self._fac_get_pto_vta_actual()
    if pto <= 0:
        self.fac_num_preview_var.set('Próx. número local: sin talonario')
        return
    nxt = self._fac_next_local_nro(pto_vta=pto, tipo_desc=tipo)
    self.fac_num_preview_var.set(f'Próx. número local: PV {pto:04d} / {nxt:08d}')


def _fac_refresh_talonarios(self, *_):
    if not hasattr(self, 'fac_talonario_combo') or not hasattr(self, 'fac_talonario_var'):
        return
    try:
        tipo = self.fac_tipo_var.get()
    except Exception:
        tipo = ''
    items = self._fac_talonarios_para_tipo(tipo)
    if not items:
        items = self._fac_talonarios_cfg()
    valores = []
    mapa = {}
    for tal in items:
        disp = _fac_talonario_display(tal)
        valores.append(disp)
        mapa[disp] = tal
    self._fac_talonario_map = mapa
    try:
        actual = str(self.fac_talonario_var.get() or '').strip()
    except Exception:
        actual = ''
    if actual not in mapa:
        actual = valores[0] if valores else ''
    self.fac_talonario_combo['values'] = valores
    self.fac_talonario_var.set(actual)
    self._fac_refresh_num_preview()




def _fac_now_stamp() -> str:
    return datetime.now().strftime('%d/%m/%Y %H:%M:%S')


def _fac_sync_cfg(self) -> dict:
    try:
        cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else load_json(ARCHIVO_AFIP_CFG, {})
    except Exception:
        cfg = load_json(ARCHIVO_AFIP_CFG, {})
    if not isinstance(cfg, dict):
        cfg = {}
    cfg.setdefault('modo_contingencia', False)
    cfg.setdefault('cola_pendientes_activa', True)
    cfg.setdefault('reintentos_afip', 1)
    return cfg


def _fac_sync_flag(val, default=False) -> bool:
    if val in (None, ''):
        return bool(default)
    if isinstance(val, str):
        return val.strip().lower() in ('1', 'true', 'si', 'sí', 'yes', 'on')
    return bool(val)


def _fac_modo_contingencia_activo(self) -> bool:
    try:
        return bool(self.fac_modo_cont_var.get())
    except Exception:
        pass
    cfg = self._fac_sync_cfg() if hasattr(self, '_fac_sync_cfg') else {}
    return _fac_sync_flag(cfg.get('modo_contingencia', False), False)


def _fac_guardar_modo_contingencia(self, *_):
    try:
        activo = bool(self.fac_modo_cont_var.get())
    except Exception:
        activo = False
    try:
        cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else load_json(ARCHIVO_AFIP_CFG, {})
        if not isinstance(cfg, dict):
            cfg = {}
        cfg['modo_contingencia'] = bool(activo)
        save_json(ARCHIVO_AFIP_CFG, cfg)
    except Exception:
        pass
    self._fac_update_sync_ui()


def _fac_sync_queue_rebuild(self, *, persist: bool = False) -> list[dict]:
    if not isinstance(getattr(self, 'facturas', None), dict):
        return []
    meta = self.facturas.setdefault('_meta', {})
    cola = []
    for rec in _fac_iter_all_records(self):
        try:
            pending = bool(rec.get('afip_sync_pending', False))
        except Exception:
            pending = False
        if not pending:
            continue
        cola.append({
            'rec_id': int(rec.get('id', 0) or 0),
            'fecha': str(rec.get('fecha', '') or ''),
            'cliente': str(rec.get('cliente', '') or ''),
            'tipo': str(rec.get('tipo', '') or ''),
            'pto_vta': str(rec.get('pto_vta', '') or ''),
            'nro': str(rec.get('nro', '') or ''),
            'estado': str(rec.get('estado', '') or ''),
            'sync_mode': str(rec.get('sync_mode', '') or ''),
            'ultimo_error': str(rec.get('afip_sync_error', '') or ''),
            'intentos': int(rec.get('afip_sync_intentos', 0) or 0),
            'ultimo_intento': str(rec.get('afip_sync_ultimo_intento', '') or ''),
        })
    meta['afip_pendientes'] = cola
    if persist:
        try:
            self._save_facturas()
        except Exception as _e_save_cola:
            try:
                log_exception('FACTURACION', 'SAVE_FACTURAS_COLA_AFIP_FALLO', _e_save_cola)
            except Exception:
                pass
    return cola


def _fac_sync_queue_summary(self) -> tuple[int, int, int]:
    cola = self._fac_sync_queue_rebuild(persist=False)
    total = len(cola)
    cont = 0
    err = 0
    for row in cola:
        modo = str(row.get('sync_mode', '') or '').upper()
        if 'CONTINGENCIA' in modo:
            cont += 1
        if str(row.get('ultimo_error', '') or '').strip():
            err += 1
    return total, cont, err


def _fac_update_sync_ui(self):
    total, cont, err = self._fac_sync_queue_summary() if hasattr(self, '_fac_sync_queue_summary') else (0, 0, 0)
    modo = self._fac_modo_contingencia_activo() if hasattr(self, '_fac_modo_contingencia_activo') else False
    if hasattr(self, 'fac_sync_info_var'):
        try:
            estado = 'Modo contingencia manual' if modo else 'AFIP online'
            cola = f' | Pendientes: {total}' if total else ''
            extra = f' | Contingencia: {cont}' if cont else ''
            err_txt = f' | Con error: {err}' if err else ''
            self.fac_sync_info_var.set(estado + cola + extra + err_txt)
        except Exception:
            pass
    if hasattr(self, 'fac_emit_btn'):
        try:
            self.fac_emit_btn.configure(text='Guardar en contingencia / cola' if modo else 'Emitir CAE y guardar PDF')
        except Exception:
            pass


def _fac_sync_history_add(rec: dict, accion: str, detalle: str = '') -> None:
    if not isinstance(rec, dict):
        return
    hist = rec.setdefault('afip_sync_historial', [])
    if not isinstance(hist, list):
        hist = []
        rec['afip_sync_historial'] = hist
    hist.append({'fecha': _fac_now_stamp(), 'accion': str(accion or ''), 'detalle': str(detalle or '')})
    if len(hist) > 50:
        del hist[:-50]


def _fac_retry_payload_from_record(self, cli: dict, rec: dict) -> dict:
    try:
        cuit = solo_digitos(cli.get('cuit', ''))
    except Exception:
        cuit = ''
    if self._fact_is_cf(cli):
        doc_tipo = 99
        doc_nro = 0
    else:
        doc_tipo = 80 if len(cuit) == 11 else 99
        doc_nro = int(cuit) if len(cuit) == 11 else 0
    concepto = int(rec.get('concepto', 1) or 1)
    fch = parse_fecha_ddmmyyyy(rec.get('fecha', ''))
    fch_cbte = fch.strftime('%Y%m%d') if fch else hoy_ymd()
    fch_serv_desde = fch_serv_hasta = fch_vto_pago = None
    if concepto in (2, 3):
        d_desde = parse_fecha_ddmmyyyy(rec.get('periodo_desde', ''))
        d_hasta = parse_fecha_ddmmyyyy(rec.get('periodo_hasta', ''))
        d_vto = parse_fecha_ddmmyyyy(rec.get('vto_pago', ''))
        fch_serv_desde = d_desde.strftime('%Y%m%d') if d_desde else None
        fch_serv_hasta = d_hasta.strftime('%Y%m%d') if d_hasta else None
        fch_vto_pago = d_vto.strftime('%Y%m%d') if d_vto else None
    cbtes_asoc = None
    asoc = rec.get('asoc') or {}
    if self._fac_tipo_requiere_asociado(rec.get('tipo', '')):
        try:
            asoc_tipo_desc = str(asoc.get('tipo', '') or '').strip()
            asoc_tipo_num = int(AFIP_TIPO_CBTE_BY_DESC.get(asoc_tipo_desc, 0) or 0)
        except Exception:
            asoc_tipo_num = 0
        asoc_pv = int(solo_digitos(str(asoc.get('pto_vta', '0'))) or 0)
        asoc_nro = int(solo_digitos(str(asoc.get('nro', '0'))) or 0)
        if asoc_tipo_num and asoc_pv > 0 and asoc_nro > 0:
            cbtes_asoc = [{'tipo': asoc_tipo_num, 'pto_vta': asoc_pv, 'nro': asoc_nro}]
    return {
        'tipo_cbte': str(rec.get('tipo', '') or ''),
        'concepto': concepto,
        'pto_vta': int(solo_digitos(str(rec.get('pto_vta', '0'))) or 0),
        'doc_tipo': doc_tipo,
        'doc_nro': doc_nro,
        'cond_iva_receptor_id': self._afip_cond_iva_receptor_id(cli),
        'imp_total': float(rec.get('total', 0) or 0),
        'imp_neto': float(rec.get('neto', 0) or 0),
        'imp_iva': float(rec.get('iva', 0) or 0),
        'iva_pct': float(rec.get('iva_pct', 0) or 0),
        'iva_detalle': list(rec.get('iva_detalle') or []),
        'fch_cbte': fch_cbte,
        'cbtes_asoc': cbtes_asoc,
        'fch_serv_desde': fch_serv_desde,
        'fch_serv_hasta': fch_serv_hasta,
        'fch_vto_pago': fch_vto_pago,
    }


def _fac_build_pending_data(self, cli: dict, *, estado: str, sync_mode: str, error_text: str = '', intentos: int = 0) -> dict:
    pto = int(self._fac_get_pto_vta_actual() or 0)
    if pto <= 0:
        raise ValueError('Configurá o seleccioná un talonario / punto de venta.')
    nro_local = self._fac_next_local_nro(pto_vta=pto, tipo_desc=self.fac_tipo_var.get())
    data = self._fac_build_data(cli, cae='', cae_vto='', nro=f'{nro_local:08d}', pto_vta=f'{pto:04d}')
    data['estado'] = str(estado or 'PENDIENTE_AFIP')
    data['afip_resultado'] = ''
    data['afip_reproceso'] = 'N'
    data['afip_observaciones'] = []
    data['afip_eventos'] = []
    data['sync_mode'] = str(sync_mode or 'CONTINGENCIA_MANUAL')
    data['afip_sync_pending'] = True
    data['afip_sync_estado'] = 'PENDIENTE'
    data['afip_sync_error'] = str(error_text or '')
    data['afip_sync_intentos'] = int(intentos or 0)
    data['afip_sync_ultimo_intento'] = _fac_now_stamp() if intentos else ''
    data['afip_sync_historial'] = []
    data['afip_reconciliacion_estado'] = ''
    data['afip_reconciliacion_detalle'] = ''
    data['afip_reconciliacion_fecha'] = ''
    data['contingencia_manual'] = ('CONTINGENCIA' in str(sync_mode or '').upper())
    return data


def _fac_save_pending_record(self, cli: dict, *, estado: str, sync_mode: str, error_text: str = '', intentos: int = 0) -> dict:
    data = self._fac_build_pending_data(cli, estado=estado, sync_mode=sync_mode, error_text=error_text, intentos=intentos)
    pdf = self._fac_pdf(cli, data)
    store_res = self._fac_store(cli, data, pdf)
    rec = store_res.get('record') or {}
    _fac_sync_history_add(rec, 'ALTA_PENDIENTE', error_text or estado)
    try:
        self._fac_sync_queue_rebuild(persist=True)
    except Exception:
        pass
    try:
        self._fac_load_hist()
    except Exception:
        pass
    try:
        self._fac_update_sync_ui()
    except Exception:
        pass
    return {'record': rec, 'pdf_path': pdf, 'store': store_res}


def _fac_show_pending_queue(self):
    cola = self._fac_sync_queue_rebuild(persist=False)
    if not cola:
        messagebox.showinfo('AFIP / Sincronización', 'No hay comprobantes pendientes en cola.')
        return
    lineas = [f'Pendientes en cola: {len(cola)}', '']
    for idx, row in enumerate(cola[:30], 1):
        comp = f"{str(row.get('pto_vta','') or '')}-{str(row.get('nro','') or '')}".strip('-')
        err = str(row.get('ultimo_error', '') or '').strip()
        if len(err) > 110:
            err = err[:107] + '...'
        lineas.append(f"{idx}. {row.get('fecha','')} | {row.get('tipo','')} | {row.get('cliente','')} | {comp} | Intentos: {row.get('intentos',0)}")
        if err:
            lineas.append(f"   Error: {err}")
    if len(cola) > 30:
        lineas.append('')
        lineas.append(f'Se muestran 30 de {len(cola)} pendientes.')
    messagebox.showinfo('AFIP / Cola de pendientes', '\n'.join(lineas))


def _fac_retry_record(self, rec: dict) -> dict:
    if not isinstance(rec, dict):
        raise ValueError('Registro inválido para reintentar.')
    cli = self._fac_cliente_snapshot_for_record(rec)
    payload = self._fac_retry_payload_from_record(cli, rec)
    intentos_prev = int(rec.get('afip_sync_intentos', 0) or 0)
    try:
        resp = self._afip_emitir_cae_wsfev1(**payload)
    except Exception as e:
        rec['afip_sync_pending'] = True
        rec['afip_sync_estado'] = 'ERROR'
        rec['afip_sync_error'] = str(e)
        rec['afip_sync_intentos'] = intentos_prev + 1
        rec['afip_sync_ultimo_intento'] = _fac_now_stamp()
        rec['estado'] = 'PENDIENTE_AFIP'
        _fac_sync_history_add(rec, 'REINTENTO_ERROR', str(e))
        self._fac_sync_queue_rebuild(persist=True)
        try:
            self._fac_load_hist()
            self._fac_update_sync_ui()
        except Exception:
            pass
        raise
    rec['pto_vta'] = str(resp.get('pto_vta', rec.get('pto_vta', '')) or rec.get('pto_vta', ''))
    rec['nro'] = str(resp.get('cbte_nro', rec.get('nro', '')) or rec.get('nro', ''))
    rec['cae'] = str(resp.get('cae', '') or '')
    rec['cae_vto'] = str(resp.get('cae_vto', '') or '')
    rec['afip_resultado'] = str(resp.get('resultado', '') or '').strip().upper()
    rec['afip_reproceso'] = str(resp.get('reproceso', '') or '')
    rec['afip_observaciones'] = list(resp.get('observaciones') or [])
    rec['afip_eventos'] = list(resp.get('eventos') or [])
    rec['estado'] = 'AUTORIZADO' if rec.get('cae') else 'RECHAZADO'
    rec['sync_mode'] = 'ONLINE_REINTENTO'
    rec['contingencia_manual'] = False
    rec['afip_sync_pending'] = False
    rec['afip_sync_estado'] = 'SINCRONIZADO'
    rec['afip_sync_error'] = ''
    rec['afip_sync_intentos'] = intentos_prev + 1
    rec['afip_sync_ultimo_intento'] = _fac_now_stamp()
    rec['afip_reconciliacion_estado'] = 'OK'
    rec['afip_reconciliacion_detalle'] = 'Comprobante sincronizado con AFIP desde la cola de pendientes.'
    rec['afip_reconciliacion_fecha'] = _fac_now_stamp()
    numeracion = {'estado': 'OK', 'observacion': ''}
    try:
        from gv_core_services import _factura_numeracion_estado, _factura_registrar_numerador
        numeracion = _factura_numeracion_estado(self.facturas, rec)
        rec['numeracion_estado'] = str(numeracion.get('estado', '') or '')
        rec['numeracion_observacion'] = str(numeracion.get('observacion', '') or '')
        _factura_registrar_numerador(self.facturas, rec)
    except Exception:
        pass
    _fac_sync_history_add(rec, 'REINTENTO_OK', f"CAE {rec.get('cae','')} | Vto {rec.get('cae_vto','')}")
    self._fac_sync_queue_rebuild(persist=True)
    try:
        self._fac_ensure_pdf_for_record(rec, force_regen=True)
    except Exception:
        pass
    try:
        self._fac_load_hist()
        self._fac_update_sync_ui()
    except Exception:
        pass
    return {'record': rec, 'warnings': ([str(numeracion.get('observacion', '') or '').strip()] if str(numeracion.get('observacion', '') or '').strip() else [])}


def _fac_retry_selected(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        messagebox.showwarning('AFIP / Sincronización', 'Seleccioná un comprobante del historial.')
        return
    if not bool(rec.get('afip_sync_pending', False)):
        messagebox.showinfo('AFIP / Sincronización', 'El comprobante seleccionado no está pendiente de sincronización.')
        return
    try:
        res = self._fac_retry_record(rec)
    except Exception as e:
        messagebox.showerror('AFIP / Sincronización', f'No se pudo reintentar el comprobante:\n\n{e}')
        return
    warns = list(res.get('warnings') or [])
    txt = ['Comprobante sincronizado con AFIP correctamente.']
    if warns:
        txt.extend(['', 'Avisos:'] + warns)
    messagebox.showinfo('AFIP / Sincronización', '\n'.join(txt))


def _fac_retry_all_pending(self):
    cola = self._fac_sync_queue_rebuild(persist=False)
    if not cola:
        messagebox.showinfo('AFIP / Sincronización', 'No hay comprobantes pendientes para reintentar.')
        return
    ok = 0
    err = 0
    detalles = []
    by_id = {int((r.get('id', 0) or 0)): r for r in _fac_iter_all_records(self)}
    for row in cola:
        rec = by_id.get(int(row.get('rec_id', 0) or 0))
        if not rec:
            continue
        try:
            self._fac_retry_record(rec)
            ok += 1
        except Exception as e:
            err += 1
            if len(detalles) < 8:
                detalles.append(f"- ID {rec.get('id','')}: {e}")
    resumen = [f'Reintentos finalizados. OK: {ok} | Error: {err}']
    if detalles:
        resumen.extend(['', 'Detalle de errores:'] + detalles)
    messagebox.showinfo('AFIP / Sincronización', '\n'.join(resumen))


def _afip_consultar_comprobante_wsfev1(self, *, tipo_cbte: str, pto_vta: int, cbte_nro: int) -> dict:
    cfg = self._afip_load_cfg()
    env = (cfg.get('env') or 'PRODUCCION').upper()
    cuit_emisor = solo_digitos(str(cfg.get('cuit_emisor', '')))
    cert_path = (cfg.get('cert_path') or '').strip()
    key_path = (cfg.get('key_path') or '').strip()
    cert_path_raw = cert_path
    key_path_raw = key_path
    try:
        if cert_path and (not os.path.isabs(cert_path)):
            p = os.path.join(BASE_DIR, cert_path)
            if os.path.exists(p):
                cert_path = p
            else:
                p2 = os.path.join(APP_DIR, cert_path_raw)
                if os.path.exists(p2):
                    cert_path = p2
        if key_path and (not os.path.isabs(key_path)):
            p = os.path.join(BASE_DIR, key_path)
            if os.path.exists(p):
                key_path = p
            else:
                p2 = os.path.join(APP_DIR, key_path_raw)
                if os.path.exists(p2):
                    key_path = p2
    except Exception:
        pass
    if not cuit_emisor or not cert_path or not key_path:
        raise RuntimeError('Config AFIP incompleta (cuit_emisor/cert_path/key_path)')
    token, sign = self._afip_wsaa_get_token_sign(env=env, cert_path=cert_path, key_path=key_path)
    wsfe_urls = ['https://wswhomo.afip.gov.ar/wsfev1/service.asmx'] if env == 'HOMOLOGACION' else [
        'https://servicios1.afip.gov.ar/wsfev1/service.asmx',
        'https://servicios1.afip.gob.ar/wsfev1/service.asmx',
    ]
    def _wsfe_call(*, action: str, envelope: str, req_file: str, resp_file: str):
        last_exc = None
        for _url in wsfe_urls:
            try:
                return self._afip_soap_post_requests(url=_url, action=action, envelope=envelope, req_file=req_file, resp_file=resp_file)
            except Exception as e:
                last_exc = e
                continue
        raise last_exc
    ns_fe = 'http://ar.gov.afip.dif.FEV1/'
    soap_ns = 'http://schemas.xmlsoap.org/soap/envelope/'
    cbte_tipo = int(afip_cbte_tipo_num(tipo_cbte))
    body = f'''<FECompConsultar xmlns="{ns_fe}">
<Auth><Token>{token}</Token><Sign>{sign}</Sign><Cuit>{cuit_emisor}</Cuit></Auth>
<FeCompConsReq><CbteTipo>{cbte_tipo}</CbteTipo><CbteNro>{int(cbte_nro)}</CbteNro><PtoVta>{int(pto_vta)}</PtoVta></FeCompConsReq>
</FECompConsultar>'''
    env_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soap="{soap_ns}">
<soap:Body>
{body}
</soap:Body>
</soap:Envelope>'''
    xml = _wsfe_call(action=f'{ns_fe}FECompConsultar', envelope=env_xml, req_file='AFIP_COMP_CONS_REQUEST.xml', resp_file='AFIP_COMP_CONS_RESPONSE.xml')
    root = ET.fromstring(xml)
    ns = {'fe': ns_fe}
    errs = []
    for er in root.findall('.//fe:Err', namespaces=ns):
        code = er.findtext('fe:Code', default='', namespaces=ns)
        msg = er.findtext('fe:Msg', default='', namespaces=ns)
        errs.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
    obs = []
    for ob in root.findall('.//fe:Obs', namespaces=ns):
        code = ob.findtext('fe:Code', default='', namespaces=ns)
        msg = ob.findtext('fe:Msg', default='', namespaces=ns)
        obs.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
    resultado = root.findtext('.//fe:Resultado', default='', namespaces=ns) or ''
    cae = (root.findtext('.//fe:CAE', default='', namespaces=ns) or root.findtext('.//fe:CodAutorizacion', default='', namespaces=ns) or '')
    cae_vto = root.findtext('.//fe:CAEFchVto', default='', namespaces=ns) or ''
    imp_total = root.findtext('.//fe:ImpTotal', default='', namespaces=ns) or ''
    cbte_fch = root.findtext('.//fe:CbteFch', default='', namespaces=ns) or ''
    found = bool(str(cae or '').strip() or str(resultado or '').strip() or str(imp_total or '').strip())
    return {
        'found': found,
        'resultado': str(resultado or '').strip(),
        'cae': str(cae or '').strip(),
        'cae_vto': str(cae_vto or '').strip(),
        'cbte_fch': str(cbte_fch or '').strip(),
        'imp_total': str(imp_total or '').strip(),
        'errores': errs,
        'observaciones': obs,
    }



def _fac_reconciliar_selected(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        messagebox.showwarning('AFIP / Reconciliación', 'Seleccioná un comprobante del historial.')
        return
    try:
        pto = int(solo_digitos(str(rec.get('pto_vta', '0'))) or 0)
        nro = int(solo_digitos(str(rec.get('nro', '0'))) or 0)
    except Exception:
        pto = nro = 0
    if pto <= 0 or nro <= 0:
        messagebox.showwarning('AFIP / Reconciliación', 'El comprobante seleccionado no tiene punto de venta o número válido.')
        return
    try:
        resp = self._afip_consultar_comprobante_wsfev1(tipo_cbte=str(rec.get('tipo', '') or ''), pto_vta=pto, cbte_nro=nro)
    except Exception as e:
        messagebox.showerror('AFIP / Reconciliación', f'No se pudo consultar el comprobante en AFIP:\n\n{e}')
        return
    if not resp.get('found'):
        rec['afip_reconciliacion_estado'] = 'NO_ENCONTRADO'
        rec['afip_reconciliacion_detalle'] = 'AFIP no devolvió datos para el comprobante consultado.'
        rec['afip_reconciliacion_fecha'] = _fac_now_stamp()
        _fac_sync_history_add(rec, 'RECONCILIACION_NO_ENCONTRADO', '')
        self._fac_sync_queue_rebuild(persist=True)
        self._fac_load_hist()
        self._fac_update_sync_ui()
        messagebox.showwarning('AFIP / Reconciliación', 'AFIP no devolvió datos para el comprobante seleccionado.')
        return
    cae_afip = str(resp.get('cae', '') or '')
    cae_local = str(rec.get('cae', '') or '')
    detalle = []
    if cae_afip and not cae_local:
        rec['cae'] = cae_afip
        rec['cae_vto'] = str(resp.get('cae_vto', '') or '')
        rec['estado'] = 'AUTORIZADO'
        rec['afip_resultado'] = str(resp.get('resultado', '') or '').strip().upper()
        rec['afip_sync_pending'] = False
        rec['afip_sync_estado'] = 'RECONCILIADO'
        rec['afip_sync_error'] = ''
        detalle.append('El sistema no tenía CAE y se completó con la respuesta de AFIP.')
        try:
            self._fac_ensure_pdf_for_record(rec, force_regen=True)
        except Exception:
            pass
    elif cae_afip and cae_local and cae_afip != cae_local:
        rec['afip_sync_estado'] = 'DIFERENCIA'
        detalle.append(f'CAE distinto. Sistema: {cae_local} | AFIP: {cae_afip}')
    else:
        rec['afip_sync_estado'] = 'RECONCILIADO'
        detalle.append('Los datos principales del comprobante coinciden con AFIP.')
    rec['afip_reconciliacion_estado'] = 'OK' if not (cae_afip and cae_local and cae_afip != cae_local) else 'DIFERENCIA'
    rec['afip_reconciliacion_detalle'] = ' | '.join(detalle) if detalle else 'Reconciliación realizada.'
    rec['afip_reconciliacion_fecha'] = _fac_now_stamp()
    _fac_sync_history_add(rec, 'RECONCILIACION_OK', rec['afip_reconciliacion_detalle'])
    self._fac_sync_queue_rebuild(persist=True)
    self._fac_load_hist()
    self._fac_update_sync_ui()
    mensaje = ['Reconciliación finalizada.', '', f"Resultado AFIP: {resp.get('resultado','') or '-'}", f"CAE AFIP: {cae_afip or '-'}", f"Vto. CAE AFIP: {resp.get('cae_vto','') or '-'}"]
    if detalle:
        mensaje.extend(['', 'Detalle:'] + detalle)
    messagebox.showinfo('AFIP / Reconciliación', '\n'.join(mensaje))

def _fact_folder_for(self, cli: dict, fecha_ddmmyyyy: str) -> str:
    try:
        from gv_core_shared_files import build_shared_document_folder
        shared_folder = build_shared_document_folder(
            self,
            kind='pdf',
            tipo='FACTURAS',
            entidad='CONSUMIDOR FINAL' if self._fact_is_cf(cli) else cli.get('nombre', 'Cliente'),
            fecha=fecha_ddmmyyyy or hoy_str(),
            usar_entidad=True,
            usar_fecha=True,
        )
        if shared_folder:
            return shared_folder
    except Exception:
        pass

    # FACTURAS/<CLIENTE o CF>/<MM-MES YYYY>/
    os.makedirs(CARPETA_FACTURAS, exist_ok=True)
    os.makedirs(CARPETA_FACTURAS_CF, exist_ok=True)
    sub = carpeta_mes_anio_desde_fecha_str(fecha_ddmmyyyy or hoy_str())
    if self._fact_is_cf(cli):
        folder = os.path.join(CARPETA_FACTURAS_CF, sub)
        os.makedirs(folder, exist_ok=True)
        return folder
    nombre = sanitize_name(cli.get("nombre","Cliente")) or "Cliente"
    base = os.path.join(CARPETA_FACTURAS, nombre)
    os.makedirs(base, exist_ok=True)
    folder = os.path.join(base, sub)
    os.makedirs(folder, exist_ok=True)
    return folder

def _fac_invalidate_runtime_caches(self, *, clientes: bool = False, productos: bool = False, facturas: bool = False, reportes: bool = False):
    if clientes:
        for attr in (
            '_fac_clientes_cache',
            '_fac_clientes_nombre_index',
            '_fac_clientes_vals_cache',
            '_fac_cli_filter_last',
        ):
            try:
                setattr(self, attr, None)
            except Exception:
                pass
    if productos:
        for attr in ('_fac_productos_codigo_index', '_fac_productos_codigo_index_sig'):
            try:
                setattr(self, attr, None)
            except Exception:
                pass
    if facturas:
        for attr in ('_fac_facturas_flat_cache', '_fac_facturas_flat_sig', '_fac_facturas_by_cuit_cache'):
            try:
                setattr(self, attr, None)
            except Exception:
                pass
    if reportes or facturas:
        for attr in ('_fac_rep_metricas_cache', '_fac_rep_metricas_cache_sig'):
            try:
                setattr(self, attr, None)
            except Exception:
                pass


def _fac_cliente_display(self, row: dict | None) -> str:
    cli = row if isinstance(row, dict) else {}
    nombre = str(cli.get('nombre', '') or '').strip()
    cuit = str(cli.get('cuit', '') or '').strip()
    if not nombre:
        return ''
    return f"{nombre} | CUIT: {cuit}" if cuit else nombre


def _fac_clientes_ordenados_cached(self):
    cached = getattr(self, '_fac_clientes_cache', None)
    if isinstance(cached, list):
        return list(cached)
    try:
        rows = list(self._clientes_ordenados() or [])
    except Exception:
        rows = list(getattr(self, 'clientes', []) or [])
    try:
        nombre_index = {}
        key_index = {}
        vals = ['CONSUMIDOR FINAL']
        for c in rows:
            if not isinstance(c, dict):
                continue
            nombre = str(c.get('nombre', '') or '').strip()
            if nombre and nombre not in nombre_index:
                nombre_index[nombre] = c
            try:
                key = str(_cli_key_for_record(c, ensure=False) or '').strip()
            except Exception:
                key = solo_digitos(c.get('cuit', '')) or str(c.get('_uid', '') or '').strip()
            if key and key not in key_index:
                key_index[key] = c
            display = _fac_cliente_display(self, c)
            if display:
                vals.append(display)
        self._fac_clientes_cache = list(rows)
        self._fac_clientes_nombre_index = nombre_index
        self._fac_clientes_key_index = key_index
        self._fac_clientes_vals_cache = vals
    except Exception:
        pass
    return rows


def _fac_apply_client_filter_now(self):
    try:
        self._fac_cli_filter_job = None
    except Exception:
        pass
    try:
        vals = self._fac_filtrar_clientes_vals(self.fac_cli_buscar_var.get())
    except Exception:
        vals = self._fac_clientes_vals()
    try:
        self.fac_combo['values'] = vals
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_hist_combo'):
            self.fac_hist_combo['values'] = vals
    except Exception:
        pass


def _fac_schedule_filtrar_combo_clientes(self, *_):
    job = getattr(self, '_fac_cli_filter_job', None)
    if job:
        try:
            self.after_cancel(job)
        except Exception:
            pass
    try:
        self._fac_cli_filter_job = self.after(140, self._fac_apply_client_filter_now)
    except Exception:
        self._fac_cli_filter_job = None
        self._fac_apply_client_filter_now()


def _fac_ensure_producto_codigo_index(self):
    root = getattr(self, 'productos', {}) or {}
    items = []
    if isinstance(root, dict):
        items = list(root.get('items', []) or [])
    elif isinstance(root, list):
        items = list(root or [])
    sig = (id(root), len(items))
    current_sig = getattr(self, '_fac_productos_codigo_index_sig', None)
    idx = getattr(self, '_fac_productos_codigo_index', None)
    if isinstance(idx, dict) and current_sig == sig:
        return idx
    index = {}
    for item in items:
        if not isinstance(item, dict):
            continue
        for raw in (item.get('codigo_interno', ''), item.get('codigo', ''), item.get('codigo_barras', '')):
            key = _fact_norm_codigo(raw).casefold()
            if key and key not in index:
                index[key] = item
    try:
        self._fac_productos_codigo_index = index
        self._fac_productos_codigo_index_sig = sig
    except Exception:
        pass
    return index


def _fac_schedule_autocompletar_descripcion_por_codigo(self, *_):
    job = getattr(self, '_fac_cod_autocomplete_job', None)
    if job:
        try:
            self.after_cancel(job)
        except Exception:
            pass
    try:
        self._fac_cod_autocomplete_job = self.after(120, self._fac_autocompletar_descripcion_por_codigo)
    except Exception:
        self._fac_cod_autocomplete_job = None
        self._fac_autocompletar_descripcion_por_codigo()


def _fac_render_tree_rows(self, tree, rows, values_cb, iid_cb=None, selected_iid=None, chunk_size=160, delay_ms=1, tags_cb=None):
    renderer = getattr(self, '_pro15d_tree_render_rows', None)
    if callable(renderer):
        try:
            return renderer(tree, rows, values_cb, iid_cb=iid_cb, selected_iid=selected_iid, chunk_size=chunk_size, delay_ms=delay_ms, tags_cb=tags_cb)
        except Exception:
            pass
    try:
        tree.delete(*tree.get_children())
    except Exception:
        return None
    for row in list(rows or []):
        try:
            values = values_cb(row)
        except Exception:
            continue
        iid = None
        if iid_cb is not None:
            try:
                iid = iid_cb(row)
            except Exception:
                iid = None
        tags = ()
        if tags_cb is not None:
            try:
                t = tags_cb(row)
                if t:
                    tags = (t,) if isinstance(t, str) else tuple(t)
            except Exception:
                tags = ()
        try:
            if iid:
                tree.insert('', 'end', iid=str(iid), values=values, tags=tags)
            else:
                tree.insert('', 'end', values=values, tags=tags)
        except Exception:
            try:
                tree.insert('', 'end', values=values, tags=tags)
            except Exception:
                pass
    if selected_iid:
        try:
            if tree.exists(str(selected_iid)):
                tree.selection_set(str(selected_iid))
                tree.focus(str(selected_iid))
                tree.see(str(selected_iid))
        except Exception:
            pass
    return None


def _fac_reportes_tab_activa(self) -> bool:
    try:
        current = str(self.fac_subnb.select() or '')
        rep = str(self.fac_tab_rep)
        return bool(current and rep and current == rep)
    except Exception:
        return False


def _fac_schedule_report_generate(self, silent: bool = True, delay_ms: int = 180, force: bool = False):
    try:
        self._fac_rep_pending_generate = True
    except Exception:
        pass
    if not force and not _fac_reportes_tab_activa(self):
        return None
    job = getattr(self, '_fac_rep_generate_job', None)
    if job:
        try:
            self.after_cancel(job)
        except Exception:
            pass
    def _run():
        try:
            self._fac_rep_generate_job = None
        except Exception:
            pass
        try:
            self._fac_rep_pending_generate = False
        except Exception:
            pass
        try:
            self._fac_rep_generar(bool(silent))
        except Exception:
            if not silent:
                raise
    try:
        self._fac_rep_generate_job = self.after(max(30, int(delay_ms or 180)), _run)
    except Exception:
        self._fac_rep_generate_job = None
        _run()
    return None


def _fac_on_subtab_changed(self, *_):
    try:
        if self._fac_reportes_tab_activa() and bool(getattr(self, '_fac_rep_pending_generate', False)):
            self._fac_schedule_report_generate(True, delay_ms=60, force=True)
    except Exception:
        pass


def _fac_iter_records_flat_cached(self):
    data = self._fac_rep_data_source()
    clientes_map = data.get('clientes', {}) or {}
    cf = list(data.get('consumidor_final', []) or [])
    total_cli = 0
    sig_parts = [id(data), len(cf), len(clientes_map)]
    for key, lst in clientes_map.items():
        lst2 = list(lst or [])
        total_cli += len(lst2)
        sig_parts.append((str(key), len(lst2)))
    sig = tuple(sig_parts)
    if getattr(self, '_fac_facturas_flat_sig', None) == sig:
        flat = getattr(self, '_fac_facturas_flat_cache', None)
        by_cuit = getattr(self, '_fac_facturas_by_cuit_cache', None)
        if isinstance(flat, list) and isinstance(by_cuit, dict):
            return list(flat), {k: list(v) for k, v in by_cuit.items()}
    flat = list(cf)
    by_cuit = {}
    for key, lst in clientes_map.items():
        lst2 = list(lst or [])
        by_cuit[str(key)] = lst2
        flat.extend(lst2)
    try:
        self._fac_facturas_flat_sig = sig
        self._fac_facturas_flat_cache = list(flat)
        self._fac_facturas_by_cuit_cache = {k: list(v) for k, v in by_cuit.items()}
    except Exception:
        pass
    return flat, by_cuit


def _fac_rep_record_signature(self, rec) -> tuple:
    costos = rec.get('costos') if isinstance(rec.get('costos'), dict) else {}
    detalle = list(costos.get('detalle') or [])
    items = list(rec.get('items') or [])
    return (
        int(rec.get('id', 0) or 0),
        str(rec.get('fecha', '') or ''),
        str(rec.get('tipo', '') or ''),
        str(rec.get('cliente', '') or ''),
        safe_float(rec.get('neto', rec.get('total', 0))),
        safe_float(rec.get('iva', 0)),
        safe_float(rec.get('total', 0)),
        len(items),
        len(detalle),
        safe_float(costos.get('venta_neta', 0)),
        safe_float(costos.get('costo_total', 0)),
        safe_float(costos.get('margen_estimado', 0)),
    )



def _fac_cliente_cf_dict() -> dict:
    return {
        "nombre": "CONSUMIDOR FINAL",
        "cuit": "0",
        "direccion": "",
        "localidad": "",
        "provincia": "",
        "cond_iva": "Consumidor Final",
        "email": "",
        "telefono": "",
    }


def _fac_infer_cond_iva_from_tipo(tipo_desc: str, cuit: str) -> str:
    tipo_txt = str(tipo_desc or '').strip().upper()
    cuit_txt = solo_digitos(cuit)
    if not cuit_txt:
        return 'Consumidor Final'
    if (
        tipo_txt.endswith(' A')
        or 'FACTURA A' in tipo_txt
        or 'NOTA DE CRÉDITO A' in tipo_txt
        or 'NOTA DE CREDITO A' in tipo_txt
        or 'NOTA DE DÉBITO A' in tipo_txt
        or 'NOTA DE DEBITO A' in tipo_txt
    ):
        return 'Responsable Inscripto'
    return ''


def _fac_resolve_cliente_from_text(self, raw: str, fallback: dict | None = None) -> dict:
    raw_txt = str(raw or '').strip()
    if not raw_txt or raw_txt.upper() == 'CONSUMIDOR FINAL':
        return _fac_cliente_cf_dict()

    fallback_row = dict(fallback or {}) if isinstance(fallback, dict) else {}
    rows = list(getattr(self, 'clientes', []) or [])
    raw_name = raw_txt.split('| CUIT:', 1)[0].strip()
    raw_name_cf = raw_name.casefold()
    raw_cuit = solo_digitos(raw_txt)

    def _match_row(row):
        if not isinstance(row, dict):
            return False
        nombre = str(row.get('nombre', '') or '').strip()
        if not nombre:
            return False
        display = _fac_cliente_display(self, row)
        key = ''
        try:
            key = str(_cli_key_for_record(row, ensure=False) or '').strip()
        except Exception:
            key = solo_digitos(row.get('cuit', '')) or str(row.get('_uid', '') or '').strip()
        row_cuit = solo_digitos(row.get('cuit', ''))
        if display and display == raw_txt:
            return True
        if key and key == raw_txt:
            return True
        if row_cuit and raw_cuit and row_cuit == raw_cuit:
            if not raw_name or nombre.casefold() == raw_name_cf or display == raw_txt:
                return True
        if nombre == raw_name or nombre.casefold() == raw_name_cf:
            return True
        return False

    candidates = [row for row in rows if _match_row(row)]
    if len(candidates) == 1:
        return dict(candidates[0])
    if candidates and raw_cuit:
        for row in candidates:
            if solo_digitos(row.get('cuit', '')) == raw_cuit:
                return dict(row)
        return dict(candidates[0])

    if raw_cuit:
        for row in rows:
            if solo_digitos(row.get('cuit', '')) == raw_cuit:
                return dict(row)
        finder = getattr(self, '_cli_find_by_key', None)
        if callable(finder):
            try:
                row = finder(raw_cuit)
                if isinstance(row, dict):
                    return dict(row)
            except Exception:
                pass

    by_name = []
    for row in rows:
        nombre = str((row or {}).get('nombre', '') or '').strip()
        if not nombre:
            continue
        if nombre == raw_name or nombre.casefold() == raw_name_cf:
            by_name.append(row)
    if len(by_name) == 1:
        return dict(by_name[0])
    if by_name and raw_cuit:
        for row in by_name:
            if solo_digitos(row.get('cuit', '')) == raw_cuit:
                return dict(row)
        return dict(by_name[0])

    if fallback_row:
        nombre_fb = str(fallback_row.get('nombre', '') or '').strip()
        cuit_fb = solo_digitos(fallback_row.get('cuit', ''))
        es_cf_fb = (not nombre_fb) or nombre_fb.upper().startswith('CONSUMIDOR FINAL') or cuit_fb in ('', '0')
        if raw_name and (es_cf_fb or nombre_fb.casefold() != raw_name_cf):
            fallback_row['nombre'] = raw_name
            nombre_fb = raw_name
        if raw_cuit and (cuit_fb in ('', '0') or cuit_fb != raw_cuit):
            fallback_row['cuit'] = raw_cuit
            cuit_fb = raw_cuit
        if not str(fallback_row.get('direccion', '') or '').strip():
            fallback_row['direccion'] = ''
        if not str(fallback_row.get('localidad', '') or '').strip():
            fallback_row['localidad'] = ''
        if not str(fallback_row.get('provincia', '') or '').strip():
            fallback_row['provincia'] = ''
        cond_fb = str(fallback_row.get('cond_iva', '') or '').strip()
        if (not cond_fb) or (es_cf_fb and raw_cuit):
            fallback_row['cond_iva'] = _fac_infer_cond_iva_from_tipo(getattr(getattr(self, 'fac_tipo_var', None), 'get', lambda: '')(), fallback_row.get('cuit', ''))
        return fallback_row if str(fallback_row.get('nombre', '') or '').strip() else _fac_cliente_cf_dict()

    row = {
        'nombre': raw_name or raw_txt,
        'cuit': raw_cuit,
        'direccion': '',
        'localidad': '',
        'provincia': '',
        'cond_iva': _fac_infer_cond_iva_from_tipo(getattr(getattr(self, 'fac_tipo_var', None), 'get', lambda: '')(), raw_cuit),
        'email': '',
        'telefono': '',
    }
    return row if str(row.get('nombre', '') or '').strip() else _fac_cliente_cf_dict()


def _fac_force_cliente_from_raw(self, raw: str, base: dict | None = None) -> dict:
    raw_txt = str(raw or '').strip()
    if not raw_txt or raw_txt.upper() == 'CONSUMIDOR FINAL':
        return _fac_cliente_cf_dict()
    row = dict(base or {}) if isinstance(base, dict) else {}
    raw_nombre = str(raw_txt.split('| CUIT:', 1)[0] or '').strip()
    raw_cuit = solo_digitos(raw_txt)
    if raw_nombre:
        row['nombre'] = raw_nombre
    elif not str(row.get('nombre', '') or '').strip():
        row['nombre'] = raw_txt
    if raw_cuit:
        row['cuit'] = raw_cuit
    elif 'cuit' not in row:
        row['cuit'] = ''
    if not str(row.get('cond_iva', '') or '').strip():
        row['cond_iva'] = _fac_infer_cond_iva_from_tipo(getattr(getattr(self, 'fac_tipo_var', None), 'get', lambda: '')(), row.get('cuit', ''))
    for k in ('direccion', 'localidad', 'provincia', 'email', 'telefono'):
        if not str(row.get(k, '') or '').strip():
            row[k] = ''
    return row if str(row.get('nombre', '') or '').strip() else _fac_cliente_cf_dict()


def _fac_resolve_cliente_emit_final(self, raw: str, fallback: dict | None = None) -> dict:
    raw_txt = str(raw or '').strip()
    if not raw_txt:
        return _fac_resolve_cliente_from_text(self, raw_txt, fallback=fallback)
    cli = _fac_resolve_cliente_from_text(self, raw_txt, fallback=fallback)
    if raw_txt.upper() != 'CONSUMIDOR FINAL':
        cli = _fac_force_cliente_from_raw(self, raw_txt, base=cli)
    return cli


def _fac_snapshot_selected_cliente(self, *_):
    try:
        raw = str(self.fac_sel_var.get() or '').strip()
    except Exception:
        raw = ''
    if not raw:
        try:
            self._fac_selected_cliente_snapshot = _fac_cliente_cf_dict()
            self._fac_selected_cliente_raw = 'CONSUMIDOR FINAL'
        except Exception:
            pass
        return _fac_cliente_cf_dict()
    prev = getattr(self, '_fac_selected_cliente_snapshot', None)
    cli = _fac_resolve_cliente_emit_final(self, raw, fallback=prev if isinstance(prev, dict) else None)
    try:
        self._fac_selected_cliente_snapshot = dict(cli or {})
        self._fac_selected_cliente_raw = raw
    except Exception:
        pass
    return cli


def _fac_on_cliente_selected(self, *_):
    self._fac_snapshot_selected_cliente()
    self._fac_load_hist()

def _fac_clientes_vals(self):
    cached = getattr(self, '_fac_clientes_vals_cache', None)
    if isinstance(cached, list):
        return list(cached)
    _fac_clientes_ordenados_cached(self)
    cached = getattr(self, '_fac_clientes_vals_cache', None)
    if isinstance(cached, list):
        return list(cached)
    return ['CONSUMIDOR FINAL']

def _fac_refresh_combo(self):
    self._fac_invalidate_runtime_caches(clientes=True)
    actual_raw = ''
    try:
        actual_raw = str(self.fac_sel_var.get() or '').strip()
    except Exception:
        actual_raw = ''
    actual_cli = _fac_resolve_cliente_emit_final(self, actual_raw, fallback=getattr(self, '_fac_selected_cliente_snapshot', None))
    vals = self._fac_clientes_vals()
    filtro = ""
    try:
        filtro = (self.fac_cli_buscar_var.get() or "").strip()
    except Exception:
        filtro = ""
    if filtro:
        vals = self._fac_filtrar_clientes_vals(filtro)
    self.fac_combo["values"] = vals
    try:
        if hasattr(self, "fac_hist_combo"):
            self.fac_hist_combo["values"] = vals
    except Exception:
        pass
    try:
        if hasattr(self, "fac_hist_cliente_listbox"):
            self._fac_hist_cliente_listbox_refrescar()
    except Exception:
        pass
    try:
        if hasattr(self, "fac_rep_cliente_combo"):
            self.fac_rep_cliente_combo["values"] = self._fac_rep_clientes_vals()
    except Exception:
        pass
    try:
        target = _fac_cliente_display(self, actual_cli) if not self._fact_is_cf(actual_cli) else 'CONSUMIDOR FINAL'
    except Exception:
        target = actual_raw or 'CONSUMIDOR FINAL'
    if not target:
        target = 'CONSUMIDOR FINAL'
    try:
        if target in list(vals or []):
            self.fac_sel_var.set(target)
        elif actual_raw and actual_raw in list(vals or []):
            self.fac_sel_var.set(actual_raw)
        elif 'CONSUMIDOR FINAL' in list(vals or []):
            self.fac_sel_var.set('CONSUMIDOR FINAL')
        elif vals:
            self.fac_sel_var.set(vals[0])
    except Exception:
        pass
    self._fac_snapshot_selected_cliente()

def _fac_filtrar_clientes_vals(self, texto: str):
    t = (texto or "").strip()
    vals = []
    if not t or "consumidor final".find(t.lower()) >= 0:
        vals.append("CONSUMIDOR FINAL")
    for c in self._fac_clientes_ordenados_cached():
        nombre = c.get("nombre", "")
        cuit = c.get("cuit", "")
        display = _fac_cliente_display(self, c)
        if self._cliente_match(c, t, "Todos") or (t and t.lower() in str(nombre).lower()) or (solo_digitos(t) and solo_digitos(t) in solo_digitos(cuit)):
            if display:
                vals.append(display)
    return vals

def _fac_filtrar_combo_clientes(self, *_):
    self._fac_apply_client_filter_now()

def _fac_limpiar_busqueda_cliente(self):
    try:
        self.fac_cli_buscar_var.set("")
    except Exception:
        pass
    self._fac_refresh_combo()

def _fac_get_selected_cliente(self) -> dict:
    try:
        raw = str(self.fac_sel_var.get() or '').strip()
    except Exception:
        raw = ''
    snapshot = getattr(self, '_fac_selected_cliente_snapshot', None)
    cli = _fac_resolve_cliente_emit_final(self, raw, fallback=snapshot if isinstance(snapshot, dict) else None)
    try:
        self._fac_selected_cliente_snapshot = dict(cli or {})
        self._fac_selected_cliente_raw = raw or 'CONSUMIDOR FINAL'
    except Exception:
        pass
    return cli


def _fac_get_selected_cliente_for_emit(self) -> tuple[dict, str]:
    sel_raw = ''
    try:
        sel_raw = str(self.fac_combo.get() or '').strip() if hasattr(self, 'fac_combo') else ''
    except Exception:
        sel_raw = ''
    if not sel_raw:
        try:
            sel_raw = str(self.fac_sel_var.get() or '').strip()
        except Exception:
            sel_raw = ''
    snap = getattr(self, '_fac_selected_cliente_snapshot', None)
    cli = _fac_resolve_cliente_emit_final(self, sel_raw, fallback=snap if isinstance(snap, dict) else None)
    if sel_raw and sel_raw.upper() != 'CONSUMIDOR FINAL':
        raw_nombre = str(sel_raw.split('| CUIT:', 1)[0] or '').strip()
        raw_cuit = solo_digitos(sel_raw)
        if raw_nombre and str(cli.get('nombre', '') or '').strip().casefold() != raw_nombre.casefold():
            cli['nombre'] = raw_nombre
        if raw_cuit and solo_digitos(cli.get('cuit', '')) != raw_cuit:
            cli['cuit'] = raw_cuit
        if not str(cli.get('cond_iva', '') or '').strip():
            cli['cond_iva'] = _fac_infer_cond_iva_from_tipo(self.fac_tipo_var.get() if hasattr(self, 'fac_tipo_var') else '', cli.get('cuit', ''))
        for k in ('direccion', 'localidad', 'provincia', 'email', 'telefono'):
            if not str(cli.get(k, '') or '').strip():
                cli[k] = ''
        if not str(cli.get('nombre', '') or '').strip():
            cli = {
                'nombre': raw_nombre or sel_raw,
                'cuit': raw_cuit,
                'direccion': '',
                'localidad': '',
                'provincia': '',
                'cond_iva': _fac_infer_cond_iva_from_tipo(self.fac_tipo_var.get() if hasattr(self, 'fac_tipo_var') else '', raw_cuit),
                'email': '',
                'telefono': '',
            }
    else:
        cli = _fac_cliente_cf_dict()
    try:
        self._fac_selected_cliente_snapshot = dict(cli or {})
        self._fac_selected_cliente_raw = sel_raw or 'CONSUMIDOR FINAL'
    except Exception:
        pass
    return dict(cli or {}), str(sel_raw or 'CONSUMIDOR FINAL')


def _fac_resolve_cli_for_pdf(self, cli: dict | None, data: dict | None = None) -> dict:
    row = dict(cli or {}) if isinstance(cli, dict) else {}
    if not self._fact_is_cf(row):
        return row
    data = data if isinstance(data, dict) else {}
    snap = data.get('_cliente_emitido_snapshot') or data.get('cliente_snapshot') or {}
    if isinstance(snap, dict) and not self._fact_is_cf(snap):
        return dict(snap)
    raw = str(data.get('_cliente_emitido_raw', '') or '').strip()
    if raw and raw.upper() != 'CONSUMIDOR FINAL':
        fixed = _fac_resolve_cliente_emit_final(self, raw, fallback=snap if isinstance(snap, dict) else None)
        if not self._fact_is_cf(fixed):
            return dict(fixed)
    return row if row else _fac_cliente_cf_dict()


def _fact_norm_codigo(value: object) -> str:
    txt = str(value or '').strip()
    if not txt:
        return ''
    try:
        f = float(txt.replace(',', '.'))
        if abs(f - int(f)) < 1e-9:
            return str(int(f))
    except Exception:
        pass
    return txt


def _fact_buscar_producto_por_codigo(self, codigo: str) -> dict | None:
    codigo_norm = _fact_norm_codigo(codigo).casefold()
    if not codigo_norm:
        return None
    try:
        index = self._fac_ensure_producto_codigo_index()
    except Exception:
        index = {}
    item = index.get(codigo_norm) if isinstance(index, dict) else None
    if item is not None:
        return item
    root = getattr(self, 'productos', {}) or {}
    items = []
    if isinstance(root, dict):
        items = list(root.get('items', []) or [])
    elif isinstance(root, list):
        items = list(root or [])
    for item in items:
        if not isinstance(item, dict):
            continue
        for raw in (item.get('codigo_interno', '') or '', item.get('codigo', '') or '', item.get('codigo_barras', '') or ''):
            if _fact_norm_codigo(raw).casefold() == codigo_norm:
                try:
                    index[codigo_norm] = item
                except Exception:
                    pass
                return item
    return None


def _fac_autocompletar_descripcion_por_codigo(self, *_):
    try:
        self._fac_cod_autocomplete_job = None
    except Exception:
        pass
    try:
        codigo = (self.fac_cod_var.get() or '').strip()
    except Exception:
        codigo = ''
    if not codigo:
        return
    prod = self._fact_buscar_producto_por_codigo(codigo)
    if not prod:
        return
    desc = str(prod.get('descripcion', '') or '').strip()
    if not desc:
        return
    try:
        self.fac_desc_var.set(desc)
    except Exception:
        pass


def _crear_tab_facturacion(self):
    frame = tk.Frame(self.notebook)
    self.notebook.add(frame, text="Facturación")

    # Subpestañas dentro de Facturación
    self.fac_subnb = ttk.Notebook(frame)
    self.fac_subnb.pack(fill="both", expand=True)

    emit = tk.Frame(self.fac_subnb)
    hist_tab = tk.Frame(self.fac_subnb)
    rep = tk.Frame(self.fac_subnb)
    self.fac_subnb.add(emit, text="Emisión")
    self.fac_subnb.add(hist_tab, text="Historial")
    self.fac_subnb.add(rep, text="Reportes")
    self.fac_tab_emit = emit
    self.fac_tab_hist = hist_tab
    self.fac_tab_rep = rep
    self.fac_subnb.bind("<<NotebookTabChanged>>", self._fac_on_subtab_changed)

    top = tk.LabelFrame(emit, text="Datos del comprobante")
    top.pack(fill="x", padx=10, pady=6)
    top.grid_columnconfigure(1, weight=1)

    self.fac_sel_var = tk.StringVar(value="CONSUMIDOR FINAL")
    self.fac_cli_buscar_var = tk.StringVar(value="")

    tk.Label(top, text="Cliente:").grid(row=0, column=0, sticky="w", padx=6, pady=(6,2))
    self.fac_combo = ttk.Combobox(top, textvariable=self.fac_sel_var, values=self._fac_clientes_vals(), width=38, height=15, state="readonly")
    self.fac_combo.grid(row=0, column=1, sticky="ew", padx=6, pady=(6,2))
    self.fac_combo.bind("<<ComboboxSelected>>", self._fac_on_cliente_selected)

    tk.Label(top, text="Buscar cliente:").grid(row=0, column=2, sticky="w", padx=(10,2), pady=(6,2))
    fac_cli_buscar_entry = tk.Entry(top, textvariable=self.fac_cli_buscar_var, width=22)
    fac_cli_buscar_entry.grid(row=0, column=3, sticky="w", padx=(0,4), pady=(6,2))
    try:
        self.fac_cli_buscar_var.trace_add("write", self._fac_schedule_filtrar_combo_clientes)
    except Exception:
        pass
    tk.Button(top, text="Mostrar todos", command=self._fac_limpiar_busqueda_cliente).grid(row=0, column=4, sticky="w", padx=(0,6), pady=(6,2))
    tk.Button(top, text="Refrescar clientes", command=self._fac_refresh_combo).grid(row=0, column=5, sticky="w", padx=6, pady=(6,2))

    tk.Label(top, text="Tipo:").grid(row=1, column=0, sticky="w", padx=6, pady=(2,6))
    self.fac_tipo_var = tk.StringVar(value="Factura B")
    self.fac_tipo_combo = ttk.Combobox(top, textvariable=self.fac_tipo_var, values=AFIP_TIPOS_COMPROBANTE_RI_VALUES, width=20, state="readonly")
    self.fac_tipo_combo.grid(row=1, column=1, sticky="w", padx=6, pady=(2,6))
    self.fac_tipo_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_on_tipo_changed())
    try:
        self.fac_tipo_var.trace_add("write", lambda *_: self._fac_on_tipo_changed())
    except Exception:
        pass

    tk.Label(top, text="Concepto:").grid(row=1, column=2, sticky="w", padx=(10,2), pady=(2,6))
    # Concepto AFIP: 1 Productos, 2 Servicios, 3 Productos y Servicios
    self.fac_concepto_var = tk.StringVar(value="Productos")
    self.fac_concepto_combo = ttk.Combobox(top, textvariable=self.fac_concepto_var,
                                          values=["Productos", "Servicios", "Productos y Servicios"],
                                          width=22, state="readonly")
    self.fac_concepto_combo.grid(row=1, column=3, sticky="w", padx=(0,4), pady=(2,6))
    self.fac_concepto_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_on_concepto_changed())
    try:
        self.fac_concepto_var.trace_add("write", lambda *_: self._fac_on_concepto_changed())
    except Exception:
        pass
    tk.Label(top, text="IVA %:").grid(row=1, column=4, sticky="w", padx=(10,2), pady=(2,6))
    self.fac_iva_var = tk.StringVar(value="21")
    ttk.Combobox(top, textvariable=self.fac_iva_var, values=["0","10.5","21","27"], width=6, state="readonly").grid(row=1, column=5, sticky="w", padx=(0,6), pady=(2,6))

    tk.Label(top, text="Fecha:").grid(row=1, column=6, sticky="w", padx=(10,2), pady=(2,6))
    self.fac_fecha_var = tk.StringVar(value=hoy_str())
    tk.Entry(top, textvariable=self.fac_fecha_var, width=10).grid(row=1, column=7, sticky="w", pady=(2,6))
    tk.Button(top, text="📅", command=lambda: self._open_date_picker(self.fac_fecha_var)).grid(row=1, column=8, sticky="w", padx=4, pady=(2,6))

    # Segunda fila: acciones divididas en dos líneas para que el botón Emitir nunca quede cortado
    acciones = tk.Frame(emit)
    acciones.pack(fill="x", padx=10, pady=(0,6))
    acciones1 = tk.Frame(acciones)
    acciones1.pack(fill='x')
    acciones2 = tk.Frame(acciones)
    acciones2.pack(fill='x', pady=(4,0))

    tk.Label(acciones1, text='Cond. venta:').pack(side='left')
    self.fac_cond_venta_var = tk.StringVar(value='Contado')
    self.fac_cond_venta_combo = ttk.Combobox(acciones1, textvariable=self.fac_cond_venta_var,
                                             values=AFIP_CONDICIONES_VENTA_VALUES, width=24, state='readonly')
    self.fac_cond_venta_combo.pack(side='left', padx=6)
    self.fac_cond_venta_combo.bind('<<ComboboxSelected>>', lambda e: self._fac_update_impacto_ui())
    try:
        self.fac_cond_venta_var.trace_add('write', lambda *_: self._fac_update_impacto_ui())
    except Exception:
        pass

    self.fac_impactar_ctacte_var = tk.BooleanVar(value=True)
    self.fac_impactar_caja_var = tk.BooleanVar(value=True)
    self.fac_impacto_ctacte_chk = tk.Checkbutton(acciones1, text='Impactar resumen de cuenta', variable=self.fac_impactar_ctacte_var)
    self.fac_impacto_ctacte_chk.pack(side='left', padx=(12,4))
    self.fac_impacto_caja_chk = tk.Checkbutton(acciones1, text='Impactar caja', variable=self.fac_impactar_caja_var)
    self.fac_impacto_caja_chk.pack(side='left', padx=(4,4))

    tk.Label(acciones2, text='Talonario:').pack(side='left')
    self.fac_talonario_var = tk.StringVar(value='')
    self.fac_talonario_combo = ttk.Combobox(acciones2, textvariable=self.fac_talonario_var, values=[], width=28, state='readonly')
    self.fac_talonario_combo.pack(side='left', padx=6)
    self.fac_talonario_combo.bind('<<ComboboxSelected>>', lambda e: self._fac_refresh_num_preview())
    self.fac_num_preview_var = tk.StringVar(value='Próx. número local: -')
    tk.Label(acciones2, textvariable=self.fac_num_preview_var).pack(side='left', padx=(8,12))

    cfg_sync = self._fac_sync_cfg() if hasattr(self, '_fac_sync_cfg') else {}
    self.fac_modo_cont_var = tk.BooleanVar(value=_fac_sync_flag(cfg_sync.get('modo_contingencia', False), False))
    tk.Checkbutton(acciones2, text='Modo contingencia', variable=self.fac_modo_cont_var, command=self._fac_guardar_modo_contingencia).pack(side='left', padx=(0,4))
    self.fac_sync_info_var = tk.StringVar(value='AFIP online')
    tk.Label(acciones2, textvariable=self.fac_sync_info_var).pack(side='left', padx=(4,0))

    self.fac_emit_btn = tk.Button(acciones2, text="Emitir CAE y guardar PDF", command=self._fac_emitir_y_guardar)
    self.fac_emit_btn.pack(side="right", padx=(8,0))

    try:
        self._fac_update_impacto_ui()
    except Exception:
        pass

    # Período de facturación (Servicios)
    self.fac_periodo_lf = tk.LabelFrame(emit, text="Período de facturación (solo Servicios / Productos y Servicios)")
    self.fac_serv_desde_var = tk.StringVar(value=hoy_str())
    self.fac_serv_hasta_var = tk.StringVar(value=hoy_str())
    self.fac_serv_vto_var = tk.StringVar(value=hoy_str())

    tk.Label(self.fac_periodo_lf, text="Desde:").grid(row=0, column=0, sticky="w", padx=6, pady=2)
    tk.Entry(self.fac_periodo_lf, textvariable=self.fac_serv_desde_var, width=10).grid(row=1, column=0, sticky="w", padx=6, pady=4)
    tk.Button(self.fac_periodo_lf, text="📅", command=lambda: self._open_date_picker(self.fac_serv_desde_var)).grid(row=1, column=1, sticky="w", padx=(0,8), pady=4)

    tk.Label(self.fac_periodo_lf, text="Hasta:").grid(row=0, column=2, sticky="w", padx=6, pady=2)
    tk.Entry(self.fac_periodo_lf, textvariable=self.fac_serv_hasta_var, width=10).grid(row=1, column=2, sticky="w", padx=6, pady=4)
    tk.Button(self.fac_periodo_lf, text="📅", command=lambda: self._open_date_picker(self.fac_serv_hasta_var)).grid(row=1, column=3, sticky="w", padx=(0,8), pady=4)

    tk.Label(self.fac_periodo_lf, text="Vto. pago:").grid(row=0, column=4, sticky="w", padx=6, pady=2)
    tk.Entry(self.fac_periodo_lf, textvariable=self.fac_serv_vto_var, width=10).grid(row=1, column=4, sticky="w", padx=6, pady=4)
    tk.Button(self.fac_periodo_lf, text="📅", command=lambda: self._open_date_picker(self.fac_serv_vto_var)).grid(row=1, column=5, sticky="w", padx=(0,8), pady=4)

    tk.Label(self.fac_periodo_lf, text="(AFIP exige período y vencimiento cuando el concepto incluye servicios)").grid(row=1, column=6, sticky="w", padx=6, pady=4)

    # Nota: no se packea acá; se muestra/oculta según el Concepto.
    # Comprobante asociado (solo para Notas de Crédito/Débito)
    self.fac_asoc_lf = tk.LabelFrame(emit, text="Comprobante asociado (solo para Notas de Crédito/Débito)")
    self.fac_asoc_tipo_var = tk.StringVar(value="Factura B")
    self.fac_asoc_pv_var = tk.StringVar(value="")
    self.fac_asoc_nro_var = tk.StringVar(value="")
    tk.Label(self.fac_asoc_lf, text="Tipo asociado:").grid(row=0, column=0, sticky="w", padx=6, pady=2)
    ttk.Combobox(self.fac_asoc_lf, textvariable=self.fac_asoc_tipo_var, values=AFIP_TIPOS_COMPROBANTE_RI_VALUES, width=20, state="readonly").grid(row=1, column=0, sticky="w", padx=6, pady=4)
    tk.Label(self.fac_asoc_lf, text="Punto de venta:").grid(row=0, column=1, sticky="w", padx=6, pady=2)
    tk.Entry(self.fac_asoc_lf, textvariable=self.fac_asoc_pv_var, width=8).grid(row=1, column=1, sticky="w", padx=6, pady=4)
    tk.Label(self.fac_asoc_lf, text="N° comprobante:").grid(row=0, column=2, sticky="w", padx=6, pady=2)
    tk.Entry(self.fac_asoc_lf, textvariable=self.fac_asoc_nro_var, width=12).grid(row=1, column=2, sticky="w", padx=6, pady=4)
    tk.Label(self.fac_asoc_lf, text="(Para Notas: completá el comprobante al que se asocia)").grid(row=1, column=3, sticky="w", padx=6, pady=4)
    # NOTA: no se packea acá; se muestra/oculta según el tipo seleccionado.

    items = tk.LabelFrame(emit, text="Items")
    self.fac_items_lf = items
    items.pack(fill="x", padx=10, pady=(0,10))


    self.fac_cod_var = tk.StringVar(value="")
    self.fac_desc_var = tk.StringVar(value="")
    self.fac_um_var = tk.StringVar(value="UNIDAD")
    self.fac_qty_var = tk.StringVar(value="1")
    self.fac_unit_var = tk.StringVar(value="0")
    self.fac_item_iva_var = tk.StringVar(value="(General)")
    self.fac_items = []

    tk.Label(items, text="Descripción").grid(row=0, column=0, sticky="w", padx=6, pady=2)
    tk.Entry(items, textvariable=self.fac_desc_var, width=44).grid(row=1, column=0, padx=6, pady=4, sticky="w")

    tk.Label(items, text="Código").grid(row=0, column=1, sticky="w", padx=6, pady=2)
    fac_cod_entry = tk.Entry(items, textvariable=self.fac_cod_var, width=12)
    fac_cod_entry.grid(row=1, column=1, padx=6, pady=4, sticky="w")
    try:
        self.fac_cod_var.trace_add("write", self._fac_schedule_autocompletar_descripcion_por_codigo)
    except Exception:
        pass
    fac_cod_entry.bind("<FocusOut>", self._fac_autocompletar_descripcion_por_codigo)
    fac_cod_entry.bind("<Return>", self._fac_autocompletar_descripcion_por_codigo)
    fac_cod_entry.bind("<KeyRelease>", self._fac_schedule_autocompletar_descripcion_por_codigo)

    tk.Label(items, text="U. Medida").grid(row=0, column=2, sticky="w", padx=6, pady=2)
    self.fac_um_combo = ttk.Combobox(items, textvariable=self.fac_um_var, values=AFIP_UNIDADES_MEDIDA_VALUES, width=18, state="readonly")
    self.fac_um_combo.grid(row=1, column=2, padx=6, pady=4, sticky="w")

    tk.Label(items, text="Cant.").grid(row=0, column=3, sticky="w", padx=6, pady=2)
    tk.Entry(items, textvariable=self.fac_qty_var, width=8).grid(row=1, column=3, padx=6, pady=4, sticky="w")

    tk.Label(items, text="P.Unit (neto)").grid(row=0, column=4, sticky="w", padx=6, pady=2)
    tk.Entry(items, textvariable=self.fac_unit_var, width=12).grid(row=1, column=4, padx=6, pady=4, sticky="w")

    tk.Label(items, text="IVA ítem %").grid(row=0, column=5, sticky="w", padx=6, pady=2)
    ttk.Combobox(items, textvariable=self.fac_item_iva_var, values=["(General)","0","10.5","21","27"], width=10, state="readonly").grid(row=1, column=5, padx=6, pady=4, sticky="w")

    tk.Button(items, text="Agregar", command=self._fac_add_item).grid(row=1, column=6, padx=6, pady=4)
    tk.Button(items, text="Quitar seleccionado", command=self._fac_del_item).grid(row=1, column=7, padx=6, pady=4)
    tk.Button(items, text="Limpiar", command=self._fac_clear_items).grid(row=1, column=8, padx=6, pady=4)
    tk.Button(items, text="Aplicar a seleccionado", command=self._fac_apply_item_fields).grid(row=1, column=9, padx=6, pady=4)

    mid = tk.Frame(emit)
    mid.pack(fill="both", expand=True, padx=10, pady=(0,10))


    self.fac_tree = ttk.Treeview(mid, columns=("cod","desc","um","qty","unit","iva","neto","total"), show="headings", height=8)
    for c,t,w,anc in [
        ("cod","CÓDIGO",90,"w"),
        ("desc","DESCRIPCIÓN",360,"w"),
        ("um","U. MEDIDA",140,"w"),
        ("qty","CANT",70,"e"),
        ("unit","P.UNIT (NETO)",120,"e"),
        ("iva","IVA%",70,"e"),
        ("neto","IMPORTE",120,"e"),
        ("total","TOTAL c/IVA",130,"e"),
    ]:
        self.fac_tree.heading(c, text=t)
        self.fac_tree.column(c, width=w, anchor=anc)

    vsb = ttk.Scrollbar(mid, orient="vertical", command=self.fac_tree.yview)
    hsb = ttk.Scrollbar(mid, orient="horizontal", command=self.fac_tree.xview)
    self.fac_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    self.fac_tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    mid.rowconfigure(0, weight=1)
    mid.columnconfigure(0, weight=1)

    bot = tk.Frame(emit)
    bot.pack(fill="x", padx=10, pady=(0,10))
    self.fac_tot_var = tk.StringVar(value="Total: $ 0,00")
    tk.Label(bot, textvariable=self.fac_tot_var, font=("Segoe UI", 11, "bold")).pack(side="left")

    hist_top = tk.LabelFrame(hist_tab, text="Consulta del historial")
    hist_top.pack(fill="x", padx=10, pady=(8,6))
    hist_top.grid_columnconfigure(1, weight=1)

    tk.Label(hist_top, text="Cliente:").grid(row=0, column=0, sticky="w", padx=6, pady=(6,2))
    self.fac_hist_combo = ttk.Combobox(hist_top, textvariable=self.fac_sel_var, values=self._fac_clientes_vals(), width=38, height=15, state="readonly")
    self.fac_hist_combo.grid(row=0, column=1, sticky="ew", padx=6, pady=(6,2))
    self.fac_hist_combo.bind("<<ComboboxSelected>>", self._fac_on_cliente_selected)

    tk.Label(hist_top, text="Buscar cliente:").grid(row=0, column=2, sticky="w", padx=(10,2), pady=(6,2))
    self.fac_hist_buscar_entry = tk.Entry(hist_top, textvariable=self.fac_cli_buscar_var, width=22)
    self.fac_hist_buscar_entry.grid(row=0, column=3, sticky="w", padx=(0,4), pady=(6,2))
    tk.Button(hist_top, text="Mostrar todos", command=self._fac_limpiar_busqueda_cliente).grid(row=0, column=4, sticky="w", padx=(0,6), pady=(6,2))
    tk.Button(hist_top, text="Refrescar clientes", command=self._fac_refresh_combo).grid(row=0, column=5, sticky="w", padx=6, pady=(6,2))

    # V_FIX_UI_PROFESIONAL: los 3 cuadros de botones apilados (Consulta /
    # Pendientes-AFIP / Cierres) se compactan en UNA sola barra de 2 filas,
    # sin perder ningún botón, para liberar espacio vertical para la lista.
    acciones_hist = tk.LabelFrame(hist_tab, text="Acciones")
    acciones_hist.pack(fill="x", padx=10, pady=(0,6))
    ah_fila1 = tk.Frame(acciones_hist)
    ah_fila1.pack(fill="x", padx=4, pady=(4,2))
    tk.Button(ah_fila1, text="Ver CF", command=self._fac_show_cf).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Ver del cliente", command=self._fac_load_hist).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Refrescar", command=self._fac_load_hist).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Usar selec. como asociado", command=self._fac_usar_hist_como_asociado).pack(side="left", padx=2)
    ttk.Separator(ah_fila1, orient="vertical").pack(side="left", fill="y", padx=8)
    tk.Button(ah_fila1, text="Ver pendientes", command=self._fac_show_pending_queue).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Reintentar selec.", command=self._fac_retry_selected).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Reintentar cola", command=self._fac_retry_all_pending).pack(side="left", padx=2)
    tk.Button(ah_fila1, text="Reconciliar AFIP", command=self._fac_reconciliar_selected).pack(side="left", padx=2)
    ah_fila2 = tk.Frame(acciones_hist)
    ah_fila2.pack(fill="x", padx=4, pady=(0,4))
    tk.Button(ah_fila2, text="Cierre fiscal", command=self._fac_cierre_fiscal_click).pack(side="left", padx=2)
    tk.Button(ah_fila2, text="Cierre comercial", command=self._fac_cierre_comercial_click).pack(side="left", padx=2)
    tk.Button(ah_fila2, text="Reimprimir PDF", command=self._fac_reimprimir_selected_pdf).pack(side="left", padx=2)
    tk.Button(ah_fila2, text="Imprimir", command=self._fac_print_selected).pack(side="left", padx=2)
    tk.Button(ah_fila2, text="Enviar", command=self._fac_send_selected).pack(side="left", padx=2)

    # V_FIX_UI_PROFESIONAL: layout maestro-detalle igual que Remitos/Órdenes
    # de Servicio: panel de clientes a la izquierda, historial + detalle a la
    # derecha.
    hist_split = ttk.PanedWindow(hist_tab, orient="horizontal")
    hist_split.pack(fill="both", expand=True, padx=10, pady=(0,10))

    fac_left = ttk.LabelFrame(hist_split, text="Clientes")
    hist_split.add(fac_left, weight=0)
    fac_left.rowconfigure(1, weight=1)
    self.fac_hist_cliente_buscar2_var = tk.StringVar(value="")
    ttk.Entry(fac_left, textvariable=self.fac_hist_cliente_buscar2_var, width=24).grid(row=0, column=0, sticky="ew", padx=6, pady=(6,4))
    fac_lb_frame = tk.Frame(fac_left)
    fac_lb_frame.grid(row=1, column=0, sticky="nsew", padx=6, pady=(0,6))
    fac_lb_frame.rowconfigure(0, weight=1)
    self.fac_hist_cliente_listbox = tk.Listbox(fac_lb_frame, exportselection=False, width=28, activestyle="none")
    fac_lb_scroll = ttk.Scrollbar(fac_lb_frame, orient="vertical", command=self.fac_hist_cliente_listbox.yview)
    self.fac_hist_cliente_listbox.configure(yscrollcommand=fac_lb_scroll.set)
    self.fac_hist_cliente_listbox.grid(row=0, column=0, sticky="nsew")
    fac_lb_scroll.grid(row=0, column=1, sticky="ns")
    self.fac_hist_cliente_buscar2_var.trace_add("write", lambda *_: self._fac_hist_cliente_listbox_refrescar())
    self.fac_hist_cliente_listbox.bind("<<ListboxSelect>>", lambda e: self._fac_hist_cliente_listbox_on_select(e))

    hist_right = ttk.PanedWindow(hist_split, orient="vertical")
    hist_split.add(hist_right, weight=1)

    hist = tk.LabelFrame(hist_right, text="Historial de facturas")
    hist_right.add(hist, weight=2)

    self.fac_hist_tree = ttk.Treeview(hist, columns=("fecha","tipo","estado","pv","nro","total","cae","cae_vto","pdf"), show="headings", height=8)
    for c,t,w in [("fecha","FECHA",90),("tipo","TIPO",140),("estado","ESTADO",110),("pv","PV",60),("nro","N°",110),("total","TOTAL",110),("cae","CAE",170),("cae_vto","VTO CAE",100),("pdf","PDF",10)]:
        self.fac_hist_tree.heading(c, text=t)
        self.fac_hist_tree.column(c, width=w, anchor=("w" if c in ("fecha","tipo","estado","cae","cae_vto") else "e"))
    # V_FIX_COLOR_PAGADOS: mismos colores que en Resúmenes de Cuenta, Órdenes
    # de Servicio y Remitos.
    self.fac_hist_tree.tag_configure("gv_pagado", background="#C6EFCE")
    self.fac_hist_tree.tag_configure("gv_parcial", background="#FFF3B0")
    # V_FIX_UI_PROFESIONAL: rayado zebra sutil (el color de pago siempre gana).
    self.fac_hist_tree.tag_configure("gv_zebra", background="#E4E9ED")
    try:
        self.fac_hist_tree.column("pdf", width=0, stretch=False)
    except Exception:
        pass
    self.fac_hist_tree.bind("<Double-1>", lambda e: self._fac_open_selected())
    self.fac_hist_tree.bind("<<TreeviewSelect>>", lambda e: self._fac_hist_on_select())
    vsb2 = ttk.Scrollbar(hist, orient="vertical", command=self.fac_hist_tree.yview)
    hsb2 = ttk.Scrollbar(hist, orient="horizontal", command=self.fac_hist_tree.xview)
    self.fac_hist_tree.configure(yscrollcommand=vsb2.set, xscrollcommand=hsb2.set)
    self.fac_hist_tree.grid(row=0, column=0, sticky="nsew", padx=6, pady=(0,0))
    vsb2.grid(row=0, column=1, sticky="ns", pady=(0,0))
    hsb2.grid(row=1, column=0, sticky="ew", padx=6, pady=(0,0))
    # V_FIX_UI_PROFESIONAL: barra de totales al pie.
    self.fac_hist_totales_var = tk.StringVar(value="")
    tk.Label(hist, textvariable=self.fac_hist_totales_var, fg="#566573", font=("Segoe UI", 9, "bold"), anchor="e").grid(row=2, column=0, columnspan=2, sticky="ew", padx=6, pady=(2,6))
    hist.rowconfigure(0, weight=1)
    hist.columnconfigure(0, weight=1)

    # V_FIX_UI_PROFESIONAL: panel de detalle con los ítems de la factura
    # seleccionada, igual que "Detalle de entregas" en Remitos.
    fac_detail = tk.LabelFrame(hist_right, text="Ítems de la factura seleccionada")
    hist_right.add(fac_detail, weight=1)
    det_cols = ("codigo","desc","um","qty","unit","iva_pct","neto","total")
    self.fac_hist_items_tv = ttk.Treeview(fac_detail, columns=det_cols, show="headings", height=5)
    det_labels = {"codigo":"Código","desc":"Descripción","um":"UM","qty":"Cant.","unit":"Precio unit.","iva_pct":"IVA %","neto":"Neto","total":"Total"}
    det_widths = {"codigo":80,"desc":260,"um":60,"qty":60,"unit":95,"iva_pct":55,"neto":95,"total":95}
    for c in det_cols:
        self.fac_hist_items_tv.heading(c, text=det_labels[c])
        self.fac_hist_items_tv.column(c, width=det_widths[c], anchor=("w" if c in ("codigo","desc","um") else "e"))
    self.fac_hist_items_tv.pack(fill="both", expand=True, padx=6, pady=6)

    self._fac_crear_tab_reportes(rep)

    self._fac_on_tipo_changed()
    self._fac_on_concepto_changed()
    self._fac_refresh_talonarios()
    self._fac_snapshot_selected_cliente()
    self._fac_bootstrap_cierre_fiscal()
    self._fac_sync_queue_rebuild(persist=False)
    self._fac_load_hist()
    self._fac_update_sync_ui()

def _fac_hist_selected_record(self) -> dict | None:
    sel = self.fac_hist_tree.selection()
    if not sel:
        return None
    try:
        rec_id = int(sel[0])
    except Exception:
        rec_id = None
    cli = self._fac_get_selected_cliente()
    try:
        rows = list(self._fac_rows_for_cliente(cli))
    except Exception:
        rows = []
    if rec_id is not None:
        for r in rows:
            try:
                if int(r.get("id") or 0) == rec_id:
                    return r
            except Exception:
                pass
    return None


def _fac_hist_cliente_listbox_refrescar(self) -> None:
    """V_FIX_UI_PROFESIONAL: llena el panel de clientes de la izquierda del
    historial de facturas, filtrado por el buscador de ese panel."""
    lb = getattr(self, "fac_hist_cliente_listbox", None)
    if lb is None:
        return
    texto = ""
    try:
        texto = str(self.fac_hist_cliente_buscar2_var.get() or "").strip().casefold()
    except Exception:
        texto = ""
    try:
        valores = [v for v in list(self._fac_clientes_vals() or []) if str(v or "").strip()]
    except Exception:
        valores = []
    if texto:
        valores = [v for v in valores if texto in str(v).casefold()]
    try:
        lb.delete(0, "end")
        for v in valores:
            lb.insert("end", v)
    except Exception:
        pass


def _fac_hist_cliente_listbox_on_select(self, event=None) -> None:
    lb = getattr(self, "fac_hist_cliente_listbox", None)
    if lb is None:
        return
    try:
        sel = lb.curselection()
        if not sel:
            return
        valor = lb.get(sel[0])
    except Exception:
        return
    try:
        self.fac_sel_var.set(valor)
    except Exception:
        pass
    try:
        self._fac_on_cliente_selected()
    except Exception:
        pass


def _fac_hist_on_select(self) -> None:
    """V_FIX_UI_PROFESIONAL: llena la tabla de ítems de la factura
    seleccionada en el historial (antes no existía ese detalle)."""
    tv = getattr(self, "fac_hist_items_tv", None)
    if tv is None:
        return
    try:
        tv.delete(*tv.get_children())
    except Exception:
        return
    rec = _fac_hist_selected_record(self)
    if not rec:
        return
    iva_general = safe_float(rec.get("iva_pct", 0) or 0)
    items = list(rec.get("items") or [])
    if not items:
        tv.insert("", "end", values=("-", "Sin ítems registrados", "", "", "", "", "", ""))
        return
    for it in items:
        try:
            qty = safe_float(it.get("qty", 0) or 0)
            unit = safe_float(it.get("unit", 0) or 0)
            iva_pct = it.get("iva_pct", None)
            iva_pct = safe_float(iva_pct) if iva_pct is not None else iva_general
            neto = qty * unit
            total_item = neto + (neto * iva_pct / 100.0)
        except Exception:
            qty = unit = iva_pct = neto = total_item = 0.0
        tv.insert("", "end", values=(
            it.get("codigo", ""), it.get("desc", ""), it.get("um", ""),
            fmt_money_es(qty), f"$ {fmt_money_es(unit)}", f"{fmt_money_es(iva_pct)}%",
            f"$ {fmt_money_es(neto)}", f"$ {fmt_money_es(total_item)}",
        ))


def _fac_estado_desde_record(self, rec: dict | None) -> str:
    rec = rec or {}
    estado = str(rec.get("estado", "") or "").strip()
    if estado:
        return estado
    if bool(rec.get('afip_sync_pending', False)):
        return 'PENDIENTE_AFIP'
    if str(rec.get("cae", "") or "").strip():
        return "AUTORIZADO"
    if str(rec.get("tipo", "") or "").strip():
        return "GUARDADO"
    return ""


def _fac_record_has_asoc_completo(rec: dict | None) -> bool:
    rec = rec or {}
    asoc = rec.get('asoc') or {}
    if not isinstance(asoc, dict):
        return False
    tipo = str(asoc.get('tipo', '') or '').strip()
    pv = solo_digitos(str(asoc.get('pto_vta', '') or ''))
    nro = solo_digitos(str(asoc.get('nro', '') or ''))
    return bool(tipo and pv and nro)


def _fac_normalize_single_record(self, rec: dict | None) -> tuple[bool, list[str]]:
    rec = rec or {}
    cambios = []
    if not isinstance(rec, dict):
        return False, cambios

    cae = str(rec.get('cae', '') or '').strip()
    pending = bool(rec.get('afip_sync_pending', False))
    sync_mode = str(rec.get('sync_mode', '') or '').strip().upper()
    sync_estado = str(rec.get('afip_sync_estado', '') or '').strip().upper()
    estado = str(rec.get('estado', '') or '').strip().upper()

    if 'cliente_snapshot' not in rec or not isinstance(rec.get('cliente_snapshot'), dict) or not rec.get('cliente_snapshot', {}).get('nombre'):
        try:
            rec['cliente_snapshot'] = self._fac_cliente_snapshot_for_record(rec)
            cambios.append('cliente_snapshot')
        except Exception:
            pass
    if 'emisor_snapshot' not in rec or not isinstance(rec.get('emisor_snapshot'), dict):
        try:
            rec['emisor_snapshot'] = self._fac_emisor_snapshot()
            cambios.append('emisor_snapshot')
        except Exception:
            pass

    try:
        pto = int(solo_digitos(str(rec.get('pto_vta', '') or '0')) or 0)
    except Exception:
        pto = 0
    if pto > 0:
        pto_fmt = f'{pto:04d}'
        if str(rec.get('pto_vta', '') or '') != pto_fmt:
            rec['pto_vta'] = pto_fmt
            cambios.append('pto_vta')
    try:
        nro_num = int(solo_digitos(str(rec.get('nro', '') or '0')) or 0)
    except Exception:
        nro_num = 0
    if nro_num > 0:
        nro_fmt = f'{nro_num:08d}'
        if str(rec.get('nro', '') or '') != nro_fmt:
            rec['nro'] = nro_fmt
            cambios.append('nro')

    tal_id = str(rec.get('talonario_id', '') or '').strip()
    tal_nombre = str(rec.get('talonario_nombre', '') or '').strip()
    if pto > 0 and (not tal_id or not tal_nombre):
        try:
            talonarios = self._fac_talonarios_cfg() if hasattr(self, '_fac_talonarios_cfg') else []
        except Exception:
            talonarios = []
        tal = next((t for t in talonarios if int(t.get('pto_vta', 0) or 0) == pto), None)
        if tal:
            if not tal_id:
                rec['talonario_id'] = str(tal.get('id', '') or '')
                cambios.append('talonario_id')
            if not tal_nombre:
                rec['talonario_nombre'] = str(tal.get('nombre', '') or '')
                cambios.append('talonario_nombre')

    if cae:
        if pending:
            rec['afip_sync_pending'] = False
            cambios.append('afip_sync_pending')
        if estado != 'AUTORIZADO':
            rec['estado'] = 'AUTORIZADO'
            cambios.append('estado')
        if not sync_estado or sync_estado in ('PENDIENTE', 'ERROR', 'GUARDADO'):
            rec['afip_sync_estado'] = 'SINCRONIZADO'
            cambios.append('afip_sync_estado')
        if str(rec.get('afip_resultado', '') or '').strip().upper() != 'A':
            rec['afip_resultado'] = 'A'
            cambios.append('afip_resultado')
        if str(rec.get('afip_sync_error', '') or '').strip():
            rec['afip_sync_error'] = ''
            cambios.append('afip_sync_error')
        if bool(rec.get('contingencia_manual', False)) and 'CONTINGENCIA' not in sync_mode:
            rec['contingencia_manual'] = False
            cambios.append('contingencia_manual')
    else:
        if pending:
            if estado not in ('PENDIENTE_AFIP', 'ERROR_AFIP', 'PENDIENTE'):
                rec['estado'] = 'PENDIENTE_AFIP'
                cambios.append('estado')
            if not sync_estado:
                rec['afip_sync_estado'] = 'PENDIENTE'
                cambios.append('afip_sync_estado')
        else:
            estado_obj = 'GUARDADO'
            if 'CONTINGENCIA' in sync_mode:
                estado_obj = 'PENDIENTE_AFIP'
            if estado != estado_obj:
                rec['estado'] = estado_obj
                cambios.append('estado')
            if not sync_estado:
                rec['afip_sync_estado'] = ('PENDIENTE' if 'CONTINGENCIA' in sync_mode else 'GUARDADO')
                cambios.append('afip_sync_estado')

    if 'afip_sync_historial' not in rec or not isinstance(rec.get('afip_sync_historial'), list):
        rec['afip_sync_historial'] = []
        cambios.append('afip_sync_historial')
    if 'afip_observaciones' not in rec or not isinstance(rec.get('afip_observaciones'), list):
        rec['afip_observaciones'] = list(rec.get('afip_observaciones') or [])
        cambios.append('afip_observaciones')
    if 'afip_eventos' not in rec or not isinstance(rec.get('afip_eventos'), list):
        rec['afip_eventos'] = list(rec.get('afip_eventos') or [])
        cambios.append('afip_eventos')
    if 'afip_reconciliacion_estado' not in rec:
        rec['afip_reconciliacion_estado'] = ''
        cambios.append('afip_reconciliacion_estado')
    if 'afip_reconciliacion_detalle' not in rec:
        rec['afip_reconciliacion_detalle'] = ''
        cambios.append('afip_reconciliacion_detalle')
    if 'afip_reconciliacion_fecha' not in rec:
        rec['afip_reconciliacion_fecha'] = ''
        cambios.append('afip_reconciliacion_fecha')
    if 'pdf_repr_version' not in rec or not str(rec.get('pdf_repr_version', '') or '').strip():
        rec['pdf_repr_version'] = '7D'
        cambios.append('pdf_repr_version')
    return bool(cambios), cambios


def _fac_fiscal_auditoria(self, *, aplicar_fix: bool = False) -> dict:
    resumen = {
        'total': 0,
        'autorizados': 0,
        'pendientes': 0,
        'errores_sync': 0,
        'diferencias': 0,
        'guardados_sin_cae': 0,
        'sin_pdf': 0,
        'notas_sin_asoc': 0,
        'duplicados': [],
        'saltos': [],
        'reparados': 0,
        'cambios': [],
    }
    numeracion = defaultdict(set)
    hubo_cambios = False
    for rec in self._fac_iter_all_records():
        if not isinstance(rec, dict):
            continue
        resumen['total'] += 1
        if aplicar_fix:
            changed, changes = self._fac_normalize_single_record(rec)
            if changed:
                hubo_cambios = True
                resumen['reparados'] += 1
                if len(resumen['cambios']) < 25:
                    resumen['cambios'].append(f"ID {rec.get('id','?')}: " + ', '.join(changes[:8]))
        cae = str(rec.get('cae', '') or '').strip()
        pending = bool(rec.get('afip_sync_pending', False))
        sync_estado = str(rec.get('afip_sync_estado', '') or '').strip().upper()
        estado = str(rec.get('estado', '') or '').strip().upper()
        if cae:
            resumen['autorizados'] += 1
        elif pending:
            resumen['pendientes'] += 1
        else:
            resumen['guardados_sin_cae'] += 1
        if sync_estado in ('ERROR', 'DIFERENCIA') or estado in ('ERROR_AFIP', 'DIFERENCIA') or str(rec.get('afip_sync_error', '') or '').strip():
            resumen['errores_sync'] += 1
        if sync_estado == 'DIFERENCIA' or str(rec.get('afip_reconciliacion_estado', '') or '').strip().upper() == 'DIFERENCIA':
            resumen['diferencias'] += 1
        pdf_path = str(rec.get('pdf_path', '') or '').strip()
        if not pdf_path or not os.path.exists(pdf_path):
            resumen['sin_pdf'] += 1
        tipo = str(rec.get('tipo', '') or '')
        if self._fac_tipo_requiere_asociado(tipo) and not _fac_record_has_asoc_completo(rec):
            resumen['notas_sin_asoc'] += 1
        try:
            pto = int(solo_digitos(str(rec.get('pto_vta', '') or '0')) or 0)
            nro = int(solo_digitos(str(rec.get('nro', '') or '0')) or 0)
        except Exception:
            pto = nro = 0
        if pto > 0 and nro > 0 and tipo:
            key = (tipo.strip().upper(), pto)
            if nro in numeracion[key]:
                resumen['duplicados'].append({'tipo': tipo, 'pto_vta': pto, 'nro': nro, 'id': rec.get('id')})
            else:
                numeracion[key].add(nro)

    for (tipo, pto), nums in numeracion.items():
        if len(nums) < 2:
            continue
        seq = sorted(nums)
        prev = seq[0]
        for cur in seq[1:]:
            if cur > prev + 1:
                resumen['saltos'].append({'tipo': tipo, 'pto_vta': pto, 'desde': prev, 'hasta': cur})
            prev = cur

    if aplicar_fix and hubo_cambios:
        try:
            self._fac_sync_queue_rebuild(persist=True)
        except Exception:
            try:
                self._save_facturas()
            except Exception as _e_save_fix:
                try:
                    log_exception('FACTURACION', 'SAVE_FACTURAS_FIX_NUMERACION_FALLO', _e_save_fix)
                except Exception:
                    pass
        try:
            self._fac_load_hist()
        except Exception:
            pass
        try:
            self._fac_update_sync_ui()
        except Exception:
            pass
    return resumen


def _fac_cierre_fiscal_click(self):
    resumen = self._fac_fiscal_auditoria(aplicar_fix=True)
    lineas = [
        'Cierre fiscal / auditoría completado.',
        '',
        f"Comprobantes totales: {resumen['total']}",
        f"Autorizados con CAE: {resumen['autorizados']}",
        f"Pendientes AFIP: {resumen['pendientes']}",
        f"Guardados sin CAE: {resumen['guardados_sin_cae']}",
        f"Errores de sincronización: {resumen['errores_sync']}",
        f"Diferencias con AFIP: {resumen['diferencias']}",
        f"PDF faltantes: {resumen['sin_pdf']}",
        f"Notas sin comprobante asociado: {resumen['notas_sin_asoc']}",
        f"Registros normalizados/reparados: {resumen['reparados']}",
    ]
    if resumen['duplicados']:
        lineas += ['', 'Duplicados detectados (primeros 10):']
        for row in resumen['duplicados'][:10]:
            lineas.append(f"- {row['tipo']} PV {int(row['pto_vta']):04d} N° {int(row['nro']):08d} (ID {row.get('id','?')})")
    if resumen['saltos']:
        lineas += ['', 'Saltos de numeración detectados (primeros 10):']
        for row in resumen['saltos'][:10]:
            lineas.append(f"- {row['tipo']} PV {int(row['pto_vta']):04d}: entre {int(row['desde']):08d} y {int(row['hasta']):08d}")
    if resumen['cambios']:
        lineas += ['', 'Cambios aplicados (primeros 25):']
        lineas.extend(f'- {txt}' for txt in resumen['cambios'])
    if (not resumen['duplicados']) and (not resumen['saltos']) and resumen['pendientes'] == 0 and resumen['errores_sync'] == 0 and resumen['notas_sin_asoc'] == 0:
        lineas += ['', 'Estado general: circuito fiscal estable.']
    else:
        lineas += ['', 'Estado general: revisá pendientes / diferencias / numeración antes del cierre final.']
    messagebox.showinfo('Cierre fiscal', '\n'.join(lineas))


def _fac_bootstrap_cierre_fiscal(self):
    try:
        self._fac_fiscal_auditoria(aplicar_fix=True)
    except Exception:
        pass


def _fac_comercial_auditoria(self, *, aplicar_fix: bool = False) -> dict:
    return svc_cierre_comercial(self, aplicar_fix=aplicar_fix)



def _fac_cierre_comercial_click(self):
    resumen = self._fac_comercial_auditoria(aplicar_fix=True)
    antes = resumen.get('antes', {}) or {}
    despues = resumen.get('despues', {}) or {}
    reparados = resumen.get('reparados', {}) or {}
    lineas = [
        'Cierre comercial / auditoría completado.',
        '',
        f"Facturas totales: {int(despues.get('facturas_total', 0) or 0)}",
        f"Ventas con impacto en caja: {int(despues.get('ventas_caja_esperadas', 0) or 0)}",
        f"Ventas con impacto en cuenta corriente: {int(despues.get('ventas_ctacte_esperadas', 0) or 0)}",
        f"Compras totales: {int(despues.get('compras_total', 0) or 0)}",
        f"Compras en estado COMPRADO: {int(despues.get('compras_compradas', 0) or 0)}",
        f"Productos totales: {int(resumen.get('productos_total', 0) or 0)}",
        f"Stock total: {safe_float(resumen.get('stock_total', 0)):.2f}",
        f"Stock valorizado: $ {fmt_money_es(resumen.get('stock_valorizado_total', 0))}",
        f"Margen estimado sobre stock: $ {fmt_money_es(resumen.get('margen_stock_estimado_total', 0))}",
        '',
        'Pendientes después del cierre:',
        f"- Ventas caja faltantes: {int(despues.get('ventas_caja_faltantes', 0) or 0)}",
        f"- Ventas cuenta corriente faltantes: {int(despues.get('ventas_ctacte_faltantes', 0) or 0)}",
        f"- Facturas con stock faltante: {int(despues.get('facturas_stock_faltantes', 0) or 0)}",
        f"- Facturas con costos faltantes: {int(despues.get('facturas_costos_faltantes', 0) or 0)}",
        f"- Compras con stock faltante: {int(despues.get('compras_stock_faltante', 0) or 0)}",
        f"- Compras sin comprobante en proveedor: {int(despues.get('compras_proveedor_faltante', 0) or 0)}",
        f"- Ventas en cuenta corriente sin CUIT: {int(despues.get('ventas_ctacte_sin_cuit', 0) or 0)}",
        f"- Compras sin proveedor encontrado: {int(despues.get('compras_sin_proveedor', 0) or 0)}",
        f"- Compras con proveedor sin CUIT: {int(despues.get('compras_proveedor_sin_cuit', 0) or 0)}",
        '',
        'Reparaciones aplicadas:',
        f"- Caja normalizada: {int(reparados.get('ventas_caja', 0) or 0)}",
        f"- Cuenta corriente normalizada: {int(reparados.get('ventas_ctacte', 0) or 0)}",
        f"- Facturas con stock regenerado: {int(reparados.get('facturas_stock', 0) or 0)}",
        f"- Movimientos de stock regenerados: {int(reparados.get('movimientos_stock', 0) or 0)}",
        f"- Facturas con costos recalculados: {int(reparados.get('facturas_costos', 0) or 0)}",
        f"- Compras con stock regenerado: {int(reparados.get('compras_stock', 0) or 0)}",
        f"- Compras con proveedor regenerado: {int(reparados.get('compras_proveedor', 0) or 0)}",
    ]
    if int(antes.get('ventas_sin_impacto_manual', 0) or 0) > 0:
        lineas.append(f"- Ventas sin impacto por opción manual: {int(antes.get('ventas_sin_impacto_manual', 0) or 0)}")
    cambios = list(resumen.get('cambios') or [])
    if cambios:
        lineas += ['', 'Cambios aplicados (primeros 20):']
        lineas.extend(f'- {txt}' for txt in cambios[:20])
    warnings = list(resumen.get('warnings') or [])
    if warnings:
        lineas += ['', 'Avisos (primeros 20):']
        lineas.extend(f'- {txt}' for txt in warnings[:20])
    if resumen.get('ok'):
        lineas += ['', 'Estado general: circuito comercial completo y estable.']
    else:
        lineas += ['', 'Estado general: quedaron observaciones para revisar.']
    messagebox.showinfo('Cierre comercial', '\n'.join(lineas))


def _fac_usar_hist_como_asociado(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        messagebox.showwarning("Facturación", "Seleccioná un comprobante del historial.")
        return
    tipo = str(rec.get("tipo", "") or "").strip()
    pv = str(rec.get("pto_vta", "") or "").strip()
    nro = str(rec.get("nro", "") or "").strip()
    if not tipo or not pv or not nro:
        messagebox.showwarning("Facturación", "El comprobante seleccionado no tiene tipo, punto de venta o número.")
        return
    try:
        self.fac_asoc_tipo_var.set(tipo)
        self.fac_asoc_pv_var.set(pv)
        self.fac_asoc_nro_var.set(nro)
    except Exception:
        pass
    messagebox.showinfo("Facturación", f"Comprobante asociado cargado:\n\n{tipo} {pv}-{nro}")


def _fac_tipo_requiere_asociado(self, tipo: str) -> bool:
    t = (tipo or "").strip().upper()
    return t.startswith("NOTA DE CRÉDITO") or t.startswith("NOTA DE CREDITO") or t.startswith("NOTA DE DÉBITO") or t.startswith("NOTA DE DEBITO")

def _fac_on_tipo_changed(self):
    """Muestra/oculta el bloque de comprobante asociado según el tipo elegido."""
    try:
        tipo = self.fac_tipo_var.get()
    except Exception:
        return

    requiere = self._fac_tipo_requiere_asociado(tipo)
    if requiere:
        # setear un default coherente por letra
        try:
            if " A" in tipo:
                self.fac_asoc_tipo_var.set("Factura A")
            elif " B" in tipo:
                self.fac_asoc_tipo_var.set("Factura B")
            elif " M" in tipo:
                self.fac_asoc_tipo_var.set("Factura M")
        except Exception:
            pass

        try:
            if not self.fac_asoc_lf.winfo_ismapped():
                self.fac_asoc_lf.pack(fill="x", padx=10, pady=(0,10), before=self.fac_items_lf)
        except Exception:
            # fallback
            try:
                self.fac_asoc_lf.pack(fill="x", padx=10, pady=(0,10))
            except Exception:
                pass
    else:
        try:
            if self.fac_asoc_lf.winfo_ismapped():
                self.fac_asoc_lf.pack_forget()
        except Exception:
            pass

    try:
        self._fac_refresh_talonarios()
    except Exception:
        pass

def _fac_update_impacto_ui(self):
    cond = ''
    try:
        cond = str(self.fac_cond_venta_var.get() or '').strip()
    except Exception:
        cond = ''
    es_ctacte = 'CUENTA CORRIENTE' in cond.upper()

    try:
        if hasattr(self, 'fac_impacto_ctacte_chk'):
            self.fac_impacto_ctacte_chk.configure(state=('normal' if es_ctacte else 'disabled'))
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_impacto_caja_chk'):
            self.fac_impacto_caja_chk.configure(state=('disabled' if es_ctacte else 'normal'))
    except Exception:
        pass

    try:
        if hasattr(self, 'fac_impactar_ctacte_var') and not es_ctacte:
            self.fac_impactar_ctacte_var.set(False)
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_impactar_caja_var') and es_ctacte:
            self.fac_impactar_caja_var.set(False)
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_impactar_ctacte_var') and es_ctacte and not bool(self.fac_impactar_ctacte_var.get()):
            self.fac_impactar_ctacte_var.set(True)
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_impactar_caja_var') and (not es_ctacte) and not bool(self.fac_impactar_caja_var.get()):
            self.fac_impactar_caja_var.set(True)
    except Exception:
        pass


def _fac_get_concepto_code(self) -> int:
    """Mapea el concepto seleccionado a código AFIP (1/2/3)."""
    try:
        c = (self.fac_concepto_var.get() or "").strip()
    except Exception:
        c = "Productos"
    c_up = c.upper()
    if c_up in ("SERVICIOS", "SERVICIO"):
        return 2
    if "PRODUCTOS Y SERVICIOS" in c_up or ("PRODUCTOS" in c_up and "SERVICIOS" in c_up):
        return 3
    return 1

def _fac_on_concepto_changed(self):
    """Muestra/oculta el bloque de período según el concepto (servicios)."""
    try:
        concepto = int(self._fac_get_concepto_code())
    except Exception:
        concepto = 1
    try:
        if concepto in (2, 3):
            if not self.fac_periodo_lf.winfo_ismapped():
                self.fac_periodo_lf.pack(fill="x", padx=10, pady=(0,10), before=self.fac_items_lf)
            # Autocompletar si están vacías
            if not (self.fac_serv_desde_var.get() or "").strip():
                self.fac_serv_desde_var.set(self.fac_fecha_var.get())
            if not (self.fac_serv_hasta_var.get() or "").strip():
                self.fac_serv_hasta_var.set(self.fac_fecha_var.get())
            if not (self.fac_serv_vto_var.get() or "").strip():
                self.fac_serv_vto_var.set(self.fac_fecha_var.get())
        else:
            if self.fac_periodo_lf.winfo_ismapped():
                self.fac_periodo_lf.pack_forget()
    except Exception:
        pass

def _fac_add_item(self):
    desc = (self.fac_desc_var.get() or "").strip()
    cod = _fact_norm_codigo(self.fac_cod_var.get() or "")
    if not desc and cod:
        prod = self._fact_buscar_producto_por_codigo(cod)
        if prod:
            desc = str(prod.get('descripcion', '') or '').strip()
            try:
                self.fac_desc_var.set(desc)
            except Exception:
                pass
    if not desc:
        return
    # Unidad de medida (AFIP)
    um_lbl = (self.fac_um_var.get() or "").strip()
    um_cod, um_desc = afip_um_parse(um_lbl)

    qty = safe_float(self.fac_qty_var.get() or "1")
    unit = safe_float(self.fac_unit_var.get() or "0")
    if qty <= 0 or unit < 0:
        return

    iva_sel = (self.fac_item_iva_var.get() or "").strip()
    iva_item = None
    if iva_sel and iva_sel not in ("(General)", "(GENERAL)", "GENERAL"):
        iva_item = safe_float(iva_sel)

    prod = self._fact_buscar_producto_por_codigo(cod) if cod else None
    producto_id = int(prod.get("id") or 0) if isinstance(prod, dict) else 0

    self.fac_items.append({
        "codigo": cod,
        "producto_id": producto_id or None,
        "desc": desc,
        "um": um_cod,
        "um_desc": um_desc,
        "qty": qty,
        "unit": unit,
        "iva_pct": iva_item,  # None => usa IVA general
    })

    # reset
    self.fac_cod_var.set("")
    self.fac_desc_var.set("")
    self.fac_um_var.set("UNIDAD")
    self.fac_qty_var.set("1")
    self.fac_unit_var.set("0")
    self.fac_item_iva_var.set("(General)")
    self._fac_refresh_items()

def _fac_apply_item_fields(self):
    """Aplica Código / U.Medida / IVA% (y opcionalmente Cant/P.Unit) al ítem seleccionado."""
    sel = self.fac_tree.selection()
    if not sel:
        return
    try:
        idx = int(sel[0])
    except Exception:
        return
    if not (0 <= idx < len(self.fac_items)):
        return

    it = self.fac_items[idx]

    # Código
    it["codigo"] = _fact_norm_codigo(self.fac_cod_var.get() or "")
    prod = self._fact_buscar_producto_por_codigo(it["codigo"]) if it.get("codigo") else None
    it["producto_id"] = int(prod.get("id") or 0) if isinstance(prod, dict) and prod.get("id") else None

    # Unidad de medida
    um_lbl = (self.fac_um_var.get() or "").strip()
    um_cod, um_desc = afip_um_parse(um_lbl)
    it["um"] = um_cod
    it["um_desc"] = um_desc

    # IVA ítem
    iva_sel = (self.fac_item_iva_var.get() or "").strip()
    if iva_sel and iva_sel not in ("(General)", "(GENERAL)", "GENERAL"):
        it["iva_pct"] = safe_float(iva_sel)
    else:
        it["iva_pct"] = None

    # Cantidad y precio unitario: si son válidos, también se aplican
    qty = safe_float(self.fac_qty_var.get() or str(it.get("qty", 1)))
    unit = safe_float(self.fac_unit_var.get() or str(it.get("unit", 0)))
    if qty > 0 and unit >= 0:
        it["qty"] = qty
        it["unit"] = unit

    # Descripción (si hay algo cargado)
    desc = (self.fac_desc_var.get() or "").strip()
    if desc:
        it["desc"] = desc

    self._fac_refresh_items()

def _fac_del_item(self):
    sel = self.fac_tree.selection()
    if not sel:
        return
    idx = int(sel[0])
    if 0 <= idx < len(self.fac_items):
        self.fac_items.pop(idx)
        self._fac_refresh_items()

def _fac_clear_items(self):
    self.fac_items = []
    self._fac_refresh_items()

def _fac_calc_totales(self):
    """Calcula neto, iva, total y detalle de IVA por alícuota (para multi-IVA)."""
    iva_general = safe_float(self.fac_iva_var.get() or "0")
    det = {}  # pct -> base
    for it in self.fac_items:
        try:
            qty = float(it.get("qty", 0) or 0)
            unit = float(it.get("unit", 0) or 0)
        except Exception:
            qty = 0.0
            unit = 0.0
        base = qty * unit
        pct = it.get("iva_pct", None)
        if pct is None or pct == "":
            pct = iva_general
        try:
            pct = float(pct)
        except Exception:
            pct = iva_general
        det[pct] = det.get(pct, 0.0) + base

    detalle = []
    neto_total = 0.0
    iva_total = 0.0
    for pct in sorted(det.keys()):
        base = round(float(det[pct]), 2)
        imp = round(base * (float(pct) / 100.0), 2)
        neto_total += base
        iva_total += imp
        detalle.append({"pct": float(pct), "base": base, "importe": imp})

    neto_total = round(neto_total, 2)
    iva_total = round(iva_total, 2)
    total = round(neto_total + iva_total, 2)
    return neto_total, iva_total, total, detalle

def _fac_refresh_items(self):
    iva_general = safe_float(self.fac_iva_var.get() or "0")
    selected_iid = ''
    try:
        sel = list(self.fac_tree.selection())
        if sel:
            selected_iid = str(sel[0])
    except Exception:
        selected_iid = ''
    rows = []
    for i, it in enumerate(self.fac_items):
        try:
            qty = float(it.get("qty", 0) or 0)
            unit = float(it.get("unit", 0) or 0)
        except Exception:
            qty = 0.0
            unit = 0.0
        base = qty * unit
        pct = it.get("iva_pct", None)
        if pct is None or pct == "":
            pct = iva_general
        try:
            pct = float(pct)
        except Exception:
            pct = iva_general
        iva = base * (pct / 100.0)
        total = base + iva
        um_cod = str(it.get("um", "") or "")
        um_desc = str(it.get("um_desc", "") or "")
        if (not um_desc) and um_cod:
            um_desc = AFIP_UNIDADES_MEDIDA_BY_CODE.get(um_cod, "")
        um_lbl = (um_desc or "SIN DESCRIPCION")
        rows.append({
            'iid': str(i),
            'values': (
                it.get("codigo", ""),
                it.get("desc", ""),
                um_lbl,
                f"{qty:.2f}",
                f"{unit:.2f}",
                (f"{pct:.2f}".rstrip("0").rstrip(".")),
                fmt_money_es(base),
                fmt_money_es(total),
            ),
        })
    self._fac_render_tree_rows(
        self.fac_tree,
        rows,
        lambda row: row['values'],
        iid_cb=lambda row: row['iid'],
        selected_iid=selected_iid,
        chunk_size=120,
        delay_ms=1,
    )
    neto_total, iva_total, total, detalle = self._fac_calc_totales()
    if len(detalle) <= 1:
        iva_pct = detalle[0]["pct"] if detalle else iva_general
        self.fac_tot_var.set(
            f"Total: $ {fmt_money_es(total)}  (Neto {fmt_money_es(neto_total)} + IVA {iva_pct:g}% {fmt_money_es(iva_total)})"
        )
    else:
        partes = [f"{d['pct']:g}% {fmt_money_es(d['importe'])}" for d in detalle]
        self.fac_tot_var.set(
            f"Total: $ {fmt_money_es(total)}  (Neto {fmt_money_es(neto_total)} + IVA: " + " + ".join(partes) + ")"
        )

def _fac_load_hist(self):
    cli = self._fac_get_selected_cliente()
    rows = list(self._fac_rows_for_cliente(cli))
    selected_iid = ''
    try:
        sel = list(self.fac_hist_tree.selection())
        if sel:
            selected_iid = str(sel[0])
    except Exception:
        selected_iid = ''
    render_rows = list(reversed(rows))
    self._fac_render_tree_rows(
        self.fac_hist_tree,
        render_rows,
        lambda r: (
            r.get("fecha",""),
            r.get("tipo",""),
            self._fac_estado_desde_record(r),
            r.get("pto_vta",""),
            r.get("nro",""),
            fmt_money_es(float(r.get("total",0.0))),
            r.get("cae",""),
            r.get("cae_vto",""),
            r.get("pdf_path",""),
        ),
        iid_cb=lambda r: str(r.get('id')),
        selected_iid=selected_iid,
        chunk_size=140,
        delay_ms=1,
    )
    try:
        self._fac_update_sync_ui()
    except Exception:
        pass

def _fac_refrescar_visual_multi_pc(self):
    self._fac_invalidate_runtime_caches(clientes=True, productos=True, facturas=True, reportes=True)
    combo_value = ''
    buscar_txt = ''
    hist_selected_iid = ''
    hist_focus_iid = ''
    hist_selected_numero = ''

    try:
        combo_value = str(self.fac_sel_var.get() or '').strip()
    except Exception:
        combo_value = ''
    try:
        combo_key = str(self._cuit_from_combo(combo_value) or '').strip() if combo_value and hasattr(self, '_cuit_from_combo') else ''
    except Exception:
        combo_key = ''
    try:
        buscar_txt = str(self.fac_cli_buscar_var.get() or '').strip()
    except Exception:
        buscar_txt = ''
    try:
        sel = list(getattr(self, 'fac_hist_tree').selection())
        if sel:
            hist_selected_iid = str(sel[0])
            vals = self.fac_hist_tree.item(hist_selected_iid, 'values')
            if vals and len(vals) >= 5:
                hist_selected_numero = f"{vals[3]}-{vals[4]}"
    except Exception:
        hist_selected_iid = ''
        hist_selected_numero = ''
    try:
        hist_focus_iid = str(getattr(self, 'fac_hist_tree').focus() or '')
    except Exception:
        hist_focus_iid = ''

    try:
        if buscar_txt:
            self._fac_filtrar_combo_clientes()
        else:
            self._fac_refresh_combo()
    except Exception:
        try:
            self._fac_refresh_combo()
        except Exception:
            pass

    if combo_value:
        try:
            vals = list(self.fac_combo.cget('values') or [])
        except Exception:
            vals = []
        restored = False
        if combo_value in vals:
            try:
                self.fac_sel_var.set(combo_value)
                restored = True
            except Exception:
                restored = False
        if (not restored) and combo_key and hasattr(self, '_cuit_from_combo'):
            for val in vals:
                try:
                    if str(self._cuit_from_combo(val) or '').strip() == combo_key:
                        self.fac_sel_var.set(val)
                        restored = True
                        break
                except Exception:
                    continue
        if not restored:
            fallback = 'CONSUMIDOR FINAL' if 'CONSUMIDOR FINAL' in vals else (vals[0] if vals else '')
            if fallback:
                try:
                    self.fac_sel_var.set(fallback)
                except Exception:
                    pass
    else:
        try:
            vals = list(self.fac_combo.cget('values') or [])
        except Exception:
            vals = []
        if vals and not str(getattr(self, 'fac_sel_var').get() or '').strip():
            try:
                self.fac_sel_var.set(vals[0])
            except Exception:
                pass

    try:
        self._fac_load_hist()
    except Exception:
        pass

    target_iid = hist_selected_iid or hist_focus_iid
    try:
        tree = getattr(self, 'fac_hist_tree', None)
        if tree is not None and target_iid and tree.exists(target_iid):
            tree.selection_set(target_iid)
            tree.focus(target_iid)
            tree.see(target_iid)
        elif tree is not None and hist_selected_numero:
            for iid in tree.get_children():
                vals = tree.item(iid, 'values')
                numero = ''
                if vals and len(vals) >= 5:
                    numero = f"{vals[3]}-{vals[4]}"
                if numero == hist_selected_numero:
                    tree.selection_set(iid)
                    tree.focus(iid)
                    tree.see(iid)
                    break
    except Exception:
        pass

    try:
        self._fac_refresh_talonarios()
    except Exception:
        pass
    try:
        self._fac_sync_queue_rebuild(persist=False)
    except Exception:
        pass
    try:
        self._fac_update_sync_ui()
    except Exception:
        pass

    try:
        if hasattr(self, 'fac_rep_cliente_combo'):
            self.fac_rep_cliente_combo['values'] = self._fac_rep_clientes_vals()
        if callable(getattr(self, '_fac_rep_refresh_anios', None)):
            self._fac_rep_refresh_anios()
        if getattr(self, 'fac_rep_tree', None) is not None:
            self._fac_schedule_report_generate(True, delay_ms=220)
    except Exception:
        pass

    try:
        if callable(getattr(self, '_fac_ft_generar', None)) and getattr(self, 'fac_ft_win', None) is not None:
            self._fac_ft_generar(True)
    except Exception:
        pass

def _fac_show_cf(self):
    self.fac_sel_var.set("CONSUMIDOR FINAL")
    self._fac_load_hist()

def _fac_emisor_snapshot(self) -> dict:
    nombre = str(getattr(self, 'empresa_nombre', '') or EMPRESA_NOMBRE or '')
    lineas = list(getattr(self, 'empresa_lineas', []) or EMPRESA_LINEAS or [])
    cuit = str(getattr(self, 'empresa_cuit', '') or EMPRESA_CUIT or '')
    lineas = _fac_empresa_lineas_pdf(lineas, cuit=cuit, incluir_cuit=True)
    cond_iva = str(getattr(self, 'empresa_cond_iva', '') or 'Responsable Inscripto')
    ingresos = str(getattr(self, 'empresa_ingresos_brutos', '') or EMPRESA_INGRESOS_BRUTOS or '')
    inicio = str(getattr(self, 'empresa_inicio_actividades', '') or EMPRESA_INICIO_ACTIVIDADES or '')
    return {
        'nombre': nombre,
        'lineas': lineas,
        'cuit': cuit,
        'cond_iva': cond_iva,
        'ingresos_brutos': ingresos,
        'inicio_actividades': inicio,
    }


def _fac_cliente_snapshot_for_record(self, rec: dict | None) -> dict:
    rec = rec or {}
    snap = rec.get("cliente_snapshot") or {}
    if isinstance(snap, dict) and snap.get("nombre"):
        return dict(snap)
    cuit = solo_digitos(str(rec.get("cuit", "") or ""))
    if cuit and cuit != "0":
        try:
            for cli in (self.clientes or []):
                if solo_digitos(cli.get("cuit", "")) == cuit:
                    return {
                        "nombre": cli.get("nombre", ""),
                        "cuit": cli.get("cuit", ""),
                        "direccion": cli.get("direccion", ""),
                        "localidad": cli.get("localidad", ""),
                        "provincia": cli.get("provincia", ""),
                        "cond_iva": cli.get("cond_iva", ""),
                        "email": cli.get("email", ""),
                        "telefono": cli.get("telefono", ""),
                    }
        except Exception:
            pass
    nombre = str(rec.get("cliente", "") or "")
    return {
        "nombre": nombre or "CONSUMIDOR FINAL",
        "cuit": ("" if cuit in ("", "0") else cuit),
        "direccion": "",
        "localidad": "",
        "provincia": "",
        "cond_iva": ("Consumidor Final" if cuit in ("", "0") else ""),
        "email": "",
        "telefono": "",
    }


def _fac_record_to_pdf_data(self, rec: dict | None, *, output_path: str = "", force_reprint: bool = False) -> dict:
    rec = rec or {}
    data = {
        "fecha": rec.get("fecha", ""),
        "concepto": int(rec.get("concepto", 1) or 1),
        "periodo_desde": str(rec.get("periodo_desde", "") or ""),
        "periodo_hasta": str(rec.get("periodo_hasta", "") or ""),
        "vto_pago": str(rec.get("vto_pago", "") or ""),
        "cond_venta": str(rec.get("cond_venta", "") or ""),
        "impactar_ctacte": bool(rec.get("impactar_ctacte", True)),
        "impactar_caja": bool(rec.get("impactar_caja", True)),
        "tipo": rec.get("tipo", ""),
        "pto_vta": str(rec.get("pto_vta", "") or ""),
        "talonario_id": str(rec.get("talonario_id", "") or ""),
        "talonario_nombre": str(rec.get("talonario_nombre", "") or ""),
        "nro": str(rec.get("nro", "") or ""),
        "cae": str(rec.get("cae", "") or ""),
        "cae_vto": str(rec.get("cae_vto", "") or ""),
        "estado": str(rec.get("estado", "") or ""),
        "afip_resultado": str(rec.get("afip_resultado", "") or ""),
        "afip_reproceso": str(rec.get("afip_reproceso", "") or ""),
        "afip_observaciones": list(rec.get("afip_observaciones") or []),
        "afip_eventos": list(rec.get("afip_eventos") or []),
        "sync_mode": str(rec.get('sync_mode', '') or ''),
        "afip_sync_pending": bool(rec.get('afip_sync_pending', False)),
        "afip_sync_estado": str(rec.get('afip_sync_estado', '') or ''),
        "contingencia_manual": bool(rec.get('contingencia_manual', False)),
        "iva_pct": float(rec.get("iva_pct", 0) or 0),
        "iva_detalle": list(rec.get("iva_detalle") or []),
        "neto": float(rec.get("neto", 0) or 0),
        "iva": float(rec.get("iva", 0) or 0),
        "total": float(rec.get("total", 0) or 0),
        "items": list(rec.get("items") or []),
        "asoc": rec.get("asoc") or None,
        "moneda": str(rec.get("moneda", "PES") or "PES"),
        "cotizacion_moneda": float(rec.get("cotizacion_moneda", 1) or 1),
        "_pdf_output_path": output_path or str(rec.get("pdf_path", "") or ""),
        "_es_reimpresion": bool(force_reprint),
        "_reimpresion_num": int(rec.get("pdf_reimpresiones", 0) or 0) + (1 if force_reprint else 0),
        "_pdf_repr_version": str(rec.get("pdf_repr_version", "7D") or "7D"),
        "_emisor_snapshot": rec.get("emisor_snapshot") or {},
    }
    return data


def _fac_ensure_pdf_for_record(self, rec: dict | None, *, force_regen: bool = False) -> str:
    rec = rec or {}
    pdf_path = str(rec.get("pdf_path", "") or "")
    resolved_pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=(not force_regen))
    if resolved_pdf_path and os.path.exists(resolved_pdf_path) and not force_regen:
        return resolved_pdf_path
    cli = self._fac_cliente_snapshot_for_record(rec)
    data = self._fac_record_to_pdf_data(rec, output_path=pdf_path, force_reprint=force_regen)
    path = self._fac_pdf(cli, data)
    rec["pdf_path"] = path
    if force_regen:
        rec["pdf_reimpresiones"] = int(rec.get("pdf_reimpresiones", 0) or 0) + 1
        rec["ultima_reimpresion"] = hoy_str()
    try:
        self._save_facturas()
    except Exception as _e_save_pdf:
        try:
            log_exception('FACTURACION', 'SAVE_FACTURAS_PDF_REIMPRESION_FALLO', _e_save_pdf)
        except Exception:
            pass
    try:
        self._fac_load_hist()
    except Exception:
        pass
    return path


def _fac_reimprimir_selected_pdf(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        return
    try:
        pdf = self._fac_ensure_pdf_for_record(rec, force_regen=True)
    except Exception as e:
        messagebox.showerror("Facturación", f"No se pudo reimprimir / regenerar el PDF:\n\n{e}")
        return
    pdf = resolver_ruta_archivo_generado(pdf, source=self, kind="pdf", search=True)
    if pdf and os.path.exists(pdf):
        abrir_archivo(pdf)


def _fac_leyendas_fiscales(self, cli: dict, data: dict) -> list[str]:
    leyendas = []
    cae = str(data.get("cae", "") or "").strip()
    cae_vto = str(data.get("cae_vto", "") or "").strip()
    tipo = str(data.get("tipo", "") or "").strip()
    estado = str(data.get("estado", "") or ("AUTORIZADO" if cae else "GUARDADO")).strip()
    sync_mode = str(data.get('sync_mode', '') or '').strip().upper()
    sync_pending = bool(data.get('afip_sync_pending', False))
    if cae:
        leyendas.append("Representación impresa de comprobante electrónico fiscal.")
        leyendas.append(f"CAE: {cae}  |  Vencimiento CAE: {cae_vto or '-'}  |  Estado: {estado or 'AUTORIZADO'}")
    else:
        leyendas.append("Comprobante emitido sin CAE. Documento no válido como comprobante electrónico fiscal.")
        if sync_pending:
            leyendas.append("Este comprobante quedó pendiente de sincronización con AFIP y forma parte de la cola de contingencia / reintentos.")
        elif 'CONTINGENCIA' in sync_mode:
            leyendas.append("Comprobante guardado en modo contingencia manual. Pendiente de envío y conciliación con AFIP.")
    asoc_line = self._fac_pdf_asoc_line(data)
    if asoc_line:
        leyendas.append(re.sub(r"<[^>]+>", "", asoc_line).strip())
    if bool(data.get("_es_reimpresion")):
        nrep = int(data.get("_reimpresion_num", 1) or 1)
        leyendas.append(f"REIMPRESIÓN N° {nrep} generada desde historial con los datos fiscales guardados del comprobante.")
    else:
        leyendas.append("Original generado por el sistema.")
    moneda = str(data.get("moneda", "PES") or "PES")
    ctz = float(data.get("cotizacion_moneda", 1) or 1)
    leyendas.append(f"Moneda: {moneda}  |  Cotización: {ctz:g}")
    return [x for x in leyendas if str(x or "").strip()]


def _fac_open_selected(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        return
    try:
        pdf = self._fac_ensure_pdf_for_record(rec, force_regen=False)
    except Exception as e:
        messagebox.showerror("Facturación", f"No se pudo abrir / regenerar el PDF:\n\n{e}")
        return
    pdf = resolver_ruta_archivo_generado(pdf, source=self, kind="pdf", search=True)
    if pdf and os.path.exists(pdf):
        abrir_archivo(pdf)

def _fac_send_selected(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        return
    try:
        pdf = self._fac_ensure_pdf_for_record(rec, force_regen=False)
    except Exception as e:
        messagebox.showerror("Facturación", f"No se pudo preparar el PDF para enviar:\n\n{e}")
        return
    pdf = resolver_ruta_archivo_generado(pdf, source=self, kind="pdf", search=True)
    cli = self._fac_cliente_snapshot_for_record(rec)
    try:
        from gv_core_whatsapp_envio import pendiente_factura
        pend = pendiente_factura(self, rec)
    except Exception:
        pend = None
    self._send_dialog_pdf(pdf_path=pdf, default_email=cli.get("email",""), default_phone=cli.get("telefono",""), title="Enviar factura", categoria="factura", pendiente=pend)

def _fac_print_selected(self):
    rec = self._fac_hist_selected_record()
    if not rec:
        return
    try:
        pdf = self._fac_ensure_pdf_for_record(rec, force_regen=False)
    except Exception as e:
        messagebox.showerror("Facturación", f"No se pudo preparar el PDF para imprimir:\n\n{e}")
        return
    pdf = resolver_ruta_archivo_generado(pdf, source=self, kind="pdf", search=True)
    if pdf and os.path.exists(pdf):
        self._print_dialog(pdf)

def _fac_build_data(self, cli: dict, cae: str, cae_vto: str, nro: str, pto_vta: str) -> dict:
    iva_general = safe_float(self.fac_iva_var.get() or "0")
    neto_total, iva_total, total, detalle = self._fac_calc_totales()
    tal = self._fac_get_talonario_actual() if hasattr(self, '_fac_get_talonario_actual') else None
    return {
        "fecha": self.fac_fecha_var.get(),
        "concepto": int(self._fac_get_concepto_code()),
        "periodo_desde": (self.fac_serv_desde_var.get() if hasattr(self, "fac_serv_desde_var") else ""),
        "periodo_hasta": (self.fac_serv_hasta_var.get() if hasattr(self, "fac_serv_hasta_var") else ""),
        "vto_pago": (self.fac_serv_vto_var.get() if hasattr(self, "fac_serv_vto_var") else ""),
        "cond_venta": (self.fac_cond_venta_var.get() if hasattr(self, "fac_cond_venta_var") else "Contado"),
        "impactar_ctacte": (bool(self.fac_impactar_ctacte_var.get()) if hasattr(self, "fac_impactar_ctacte_var") else True),
        "impactar_caja": (bool(self.fac_impactar_caja_var.get()) if hasattr(self, "fac_impactar_caja_var") else True),
        "tipo": self.fac_tipo_var.get(),
        "pto_vta": str(pto_vta),
        "talonario_id": (str((tal or {}).get("id", "") or "") if tal else ""),
        "talonario_nombre": (str((tal or {}).get("nombre", "") or "") if tal else ""),
        "nro": str(nro),
        "cae": cae,
        "cae_vto": cae_vto,
        "estado": ("AUTORIZADO" if str(cae or "").strip() else "GUARDADO"),
        "afip_resultado": ("A" if str(cae or "").strip() else ""),
        "afip_reproceso": "N",
        "afip_observaciones": [],
        "afip_eventos": [],
        "sync_mode": ("CONTINGENCIA_MANUAL" if self._fac_modo_contingencia_activo() else "ONLINE"),
        "afip_sync_pending": False,
        "afip_sync_estado": ("PENDIENTE" if self._fac_modo_contingencia_activo() else "SINCRONIZADO"),
        "afip_sync_error": "",
        "afip_sync_intentos": 0,
        "afip_sync_ultimo_intento": "",
        "afip_sync_historial": [],
        "afip_reconciliacion_estado": "",
        "afip_reconciliacion_detalle": "",
        "afip_reconciliacion_fecha": "",
        "contingencia_manual": bool(self._fac_modo_contingencia_activo()),
        "iva_pct": iva_general,        # IVA por defecto
        "iva_detalle": detalle,        # detalle por alícuota (multi-IVA)
        "neto": neto_total,
        "iva": iva_total,
        "total": total,
        "items": list(self.fac_items),
        "_cliente_emitido_raw": (str(self.fac_combo.get() or self.fac_sel_var.get() or "").strip() if hasattr(self, "fac_sel_var") else "CONSUMIDOR FINAL"),
        "_cliente_emitido_snapshot": dict(cli or {}),
        "asoc": {
            "tipo": self.fac_asoc_tipo_var.get(),
            "pto_vta": self.fac_asoc_pv_var.get(),
            "nro": self.fac_asoc_nro_var.get(),
        } if self._fac_tipo_requiere_asociado(self.fac_tipo_var.get()) else None,
    }

def _fac_store(self, cli: dict, data: dict, pdf_path: str):
    return svc_factura_guardar(self, cli=cli, data=data, pdf_path=pdf_path)

def _fac_rep_clientes_vals(self):
    vals = ["Todos", "CONSUMIDOR FINAL"]
    try:
        vals += [c.get("nombre", "") for c in self._fac_clientes_ordenados_cached() if c.get("nombre", "")]
    except Exception:
        pass
    return vals

def _fac_crear_tab_reportes(self, parent):
    """Crea la subpestaña Reportes dentro de Facturación."""
    filtros = tk.LabelFrame(parent, text="Reportes de facturación, ventas y rentabilidad")
    filtros.pack(fill="x", padx=10, pady=10)

    tk.Label(filtros, text="Cliente:").grid(row=0, column=0, sticky="w", padx=6, pady=4)
    self.fac_rep_cliente_var = tk.StringVar(value="Todos")
    self.fac_rep_cliente_combo = ttk.Combobox(
        filtros,
        textvariable=self.fac_rep_cliente_var,
        values=self._fac_rep_clientes_vals(),
        width=40,
        state="readonly",
    )
    self.fac_rep_cliente_combo.grid(row=0, column=1, sticky="w", padx=6, pady=4)

    tk.Label(filtros, text="Vista:").grid(row=0, column=2, sticky="w", padx=6, pady=4)
    self.fac_rep_vista_var = tk.StringVar(value="Facturación")
    self.fac_rep_vista_combo = ttk.Combobox(
        filtros,
        textvariable=self.fac_rep_vista_var,
        values=[
            "Facturación",
            "Rentabilidad por período",
            "Rentabilidad por factura",
            "Rentabilidad por producto",
            "Ventas por cliente",
            "Ventas por producto",
            "Ventas por período",
        ],
        width=24,
        state="readonly",
    )
    self.fac_rep_vista_combo.grid(row=0, column=3, sticky="w", padx=6, pady=4)

    tk.Label(filtros, text="Período:").grid(row=0, column=4, sticky="w", padx=6, pady=4)
    self.fac_rep_tipo_var = tk.StringVar(value="Mensual")
    self.fac_rep_tipo_combo = ttk.Combobox(
        filtros,
        textvariable=self.fac_rep_tipo_var,
        values=["Mensual", "Semestral", "Anual"],
        width=14,
        state="readonly",
    )
    self.fac_rep_tipo_combo.grid(row=0, column=5, sticky="w", padx=6, pady=4)

    tk.Label(filtros, text="Año:").grid(row=0, column=6, sticky="w", padx=6, pady=4)
    self.fac_rep_anio_var = tk.StringVar(value="Todos")
    self.fac_rep_anio_combo = ttk.Combobox(
        filtros,
        textvariable=self.fac_rep_anio_var,
        values=[],
        width=10,
        state="readonly",
    )
    self.fac_rep_anio_combo.grid(row=0, column=7, sticky="w", padx=6, pady=4)

    tk.Button(filtros, text="Generar", command=self._fac_rep_generar_click).grid(row=0, column=8, sticky="w", padx=6, pady=4)
    tk.Button(filtros, text="Exportar Excel", command=self._fac_rep_export_excel).grid(row=0, column=9, sticky="w", padx=6, pady=4)
    tk.Button(filtros, text="Tableros / exportac.…", command=self._fac_ver_tableros_internos).grid(row=1, column=0, columnspan=3, sticky="w", padx=6, pady=(0, 6))
    tk.Button(filtros, text="Fiscales / técnicos…", command=self._fac_ver_reportes_fiscales_tecnicos).grid(row=1, column=8, columnspan=2, sticky="w", padx=6, pady=(0, 6))

    filtros.columnconfigure(1, weight=1)

    tabla_frame = tk.Frame(parent)
    tabla_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    self.fac_rep_tree = ttk.Treeview(tabla_frame, columns=(), show="headings", height=14)
    vsb = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.fac_rep_tree.yview)
    hsb = ttk.Scrollbar(tabla_frame, orient="horizontal", command=self.fac_rep_tree.xview)
    self.fac_rep_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    self.fac_rep_tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")
    hsb.pack(side="bottom", fill="x")

    resumen = tk.Frame(parent)
    resumen.pack(fill="x", padx=10, pady=(0, 10))
    self.fac_rep_resumen_var = tk.StringVar(value="Total facturado: $ 0,00 | Comprobantes: 0")
    tk.Label(resumen, textvariable=self.fac_rep_resumen_var, font=("Segoe UI", 11, "bold")).pack(side="left")

    self.fac_rep_export_headers = []
    self.fac_rep_export_rows = []

    self.fac_rep_cliente_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_schedule_report_generate(True, delay_ms=90, force=True))
    self.fac_rep_vista_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_rep_on_vista_changed())
    self.fac_rep_tipo_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_rep_on_tipo_changed())
    self.fac_rep_anio_combo.bind("<<ComboboxSelected>>", lambda e: self._fac_schedule_report_generate(True, delay_ms=90, force=True))

    self._fac_rep_refresh_anios()
    self._fac_rep_on_vista_changed()

def _fac_rep_refresh_anios(self):
    years = self._fac_rep_years_available()
    if not years:
        years = [datetime.now().year]
    vals = ["Todos"] + [str(y) for y in years]
    try:
        self.fac_rep_anio_combo["values"] = vals
    except Exception:
        pass
    cur = (self.fac_rep_anio_var.get() or "").strip()
    if cur not in vals:
        self.fac_rep_anio_var.set("Todos")

def _fac_rep_years_available(self):
    years = set()
    try:
        flat, _by_cuit = self._fac_iter_records_flat_cached()
        for rec in flat:
            d = parse_fecha_ddmmyyyy(str(rec.get('fecha', '') or ''))
            if d:
                years.add(d.year)
    except Exception:
        pass
    return sorted(years)

def _fac_rep_data_source(self):
    """Devuelve una estructura de facturas robusta para reportes."""
    src = None
    try:
        src = getattr(self, "facturas", None)
    except Exception:
        src = None
    if not isinstance(src, dict) or (not src.get("clientes") and not src.get("consumidor_final")):
        try:
            src = self._repo_load_facturas()
        except Exception:
            try:
                src = load_json(ARCHIVO_FACTURAS, {"_meta": {"next_num": 1}, "clientes": {}, "consumidor_final": []})
            except Exception:
                src = {"_meta": {"next_num": 1}, "clientes": {}, "consumidor_final": []}
    if not isinstance(src, dict):
        src = {"_meta": {"next_num": 1}, "clientes": {}, "consumidor_final": []}
    src.setdefault("clientes", {})
    src.setdefault("consumidor_final", [])
    src.setdefault("_meta", {}).setdefault("next_num", 1)
    return src

def _fac_rep_get_records(self):
    """Devuelve registros de facturas según el cliente elegido en Reportes."""
    data = self._fac_rep_data_source()
    try:
        cant_clientes = len((data.get('clientes', {}) or {}))
        cant_cf = len((data.get('consumidor_final', []) or []))
        log_event("REPORTES_FACTURACION", "Lectura fuente reporte", detalle=f"Clientes={cant_clientes} | Consumidor final={cant_cf}")
    except Exception:
        pass
    flat, by_cuit = self._fac_iter_records_flat_cached()
    sel = (self.fac_rep_cliente_var.get() or "Todos").strip()
    if not sel or sel == "Todos":
        return list(flat)
    if sel.upper() == "CONSUMIDOR FINAL":
        return list((data.get("consumidor_final", []) or []))
    try:
        idx = getattr(self, '_fac_clientes_nombre_index', None)
        if not isinstance(idx, dict):
            self._fac_clientes_ordenados_cached()
            idx = getattr(self, '_fac_clientes_nombre_index', None)
        c = idx.get(sel) if isinstance(idx, dict) else None
    except Exception:
        c = None
    if c is None:
        c = next((c for c in (getattr(self, 'clientes', []) or []) if c.get('nombre', '') == sel), None)
    key = self._fact_cliente_storage_key(c or {'nombre': sel}, ensure=False)
    if not key:
        return []
    return list(by_cuit.get(key, []) or [])

def _fac_rep_on_tipo_changed(self):
    """Ajusta la selección de año según el tipo de reporte."""
    vista = (getattr(self, 'fac_rep_vista_var', tk.StringVar(value='Facturación')).get() or 'Facturación').strip()
    tipo = (self.fac_rep_tipo_var.get() or "Mensual").strip()
    years = self._fac_rep_years_available()
    vals = ["Todos"] + [str(y) for y in years] if years else ["Todos", str(datetime.now().year)]
    try:
        self.fac_rep_anio_combo["values"] = vals
    except Exception:
        pass
    cur = (self.fac_rep_anio_var.get() or "").strip()
    if cur not in vals:
        self.fac_rep_anio_var.set(vals[-1] if vista in ('Facturación', 'Rentabilidad por período', 'Ventas por período') and tipo in ('Mensual', 'Semestral') else 'Todos')

    if vista in ("Facturación", "Rentabilidad por período", "Ventas por período"):
        try:
            self.fac_rep_tipo_combo.configure(state="readonly")
        except Exception:
            pass
        if tipo in ("Mensual", "Semestral"):
            if self.fac_rep_anio_var.get() == 'Todos' and years:
                self.fac_rep_anio_var.set(str(years[-1]))
            try:
                self.fac_rep_anio_combo.configure(state="readonly")
            except Exception:
                pass
        else:
            self.fac_rep_anio_var.set('Todos')
            try:
                self.fac_rep_anio_combo.configure(state="disabled")
            except Exception:
                pass
    else:
        try:
            self.fac_rep_tipo_combo.configure(state="disabled")
            self.fac_rep_anio_combo.configure(state="readonly")
        except Exception:
            pass
    self._fac_schedule_report_generate(True, delay_ms=90, force=True)

def _fac_rep_on_vista_changed(self):
    self._fac_rep_configure_tree()
    self._fac_rep_on_tipo_changed()


def _fac_rep_configure_tree(self):
    vista = (getattr(self, 'fac_rep_vista_var', tk.StringVar(value='Facturación')).get() or 'Facturación').strip()
    if vista == 'Rentabilidad por período':
        spec = [
            ('periodo', 'PERÍODO', 170, 'w'),
            ('cantidad', 'CBTES', 70, 'e'),
            ('venta', 'VENTA NETA', 120, 'e'),
            ('costo', 'COSTO', 120, 'e'),
            ('margen', 'MARGEN', 120, 'e'),
            ('margen_pct', 'MARGEN %', 90, 'e'),
        ]
        resumen = 'Rentabilidad por período: venta $ 0,00 | costo $ 0,00 | margen $ 0,00'
    elif vista == 'Rentabilidad por factura':
        spec = [
            ('fecha', 'FECHA', 95, 'w'),
            ('tipo', 'TIPO', 120, 'w'),
            ('numero', 'COMPROBANTE', 130, 'w'),
            ('cliente', 'CLIENTE', 210, 'w'),
            ('venta', 'VENTA NETA', 115, 'e'),
            ('costo', 'COSTO', 115, 'e'),
            ('margen', 'MARGEN', 115, 'e'),
            ('margen_pct', 'MARGEN %', 90, 'e'),
        ]
        resumen = 'Rentabilidad por factura: venta $ 0,00 | costo $ 0,00 | margen $ 0,00'
    elif vista == 'Rentabilidad por producto':
        spec = [
            ('codigo', 'CÓDIGO', 110, 'w'),
            ('descripcion', 'DESCRIPCIÓN', 260, 'w'),
            ('cantidad', 'CANT.', 80, 'e'),
            ('venta', 'VENTA NETA', 115, 'e'),
            ('costo', 'COSTO', 115, 'e'),
            ('margen', 'MARGEN', 115, 'e'),
            ('margen_pct', 'MARGEN %', 90, 'e'),
        ]
        resumen = 'Rentabilidad por producto: venta $ 0,00 | costo $ 0,00 | margen $ 0,00'
    elif vista == 'Ventas por cliente':
        spec = [
            ('cliente', 'CLIENTE', 240, 'w'),
            ('cantidad', 'CBTES', 70, 'e'),
            ('unidades', 'UNIDADES', 90, 'e'),
            ('neto', 'NETO', 120, 'e'),
            ('iva', 'IVA', 120, 'e'),
            ('total', 'TOTAL', 140, 'e'),
        ]
        resumen = 'Ventas por cliente: total $ 0,00 | comprobantes: 0 | clientes: 0'
    elif vista == 'Ventas por producto':
        spec = [
            ('codigo', 'CÓDIGO', 110, 'w'),
            ('descripcion', 'DESCRIPCIÓN', 260, 'w'),
            ('cantidad', 'UNIDADES', 90, 'e'),
            ('neto', 'NETO', 120, 'e'),
            ('iva', 'IVA', 120, 'e'),
            ('total', 'TOTAL', 140, 'e'),
            ('comprobantes', 'CBTES', 70, 'e'),
        ]
        resumen = 'Ventas por producto: total $ 0,00 | unidades: 0,00 | productos: 0'
    elif vista == 'Ventas por período':
        spec = [
            ('periodo', 'PERÍODO', 170, 'w'),
            ('cantidad', 'CBTES', 70, 'e'),
            ('clientes', 'CLIENTES', 80, 'e'),
            ('unidades', 'UNIDADES', 90, 'e'),
            ('neto', 'NETO', 120, 'e'),
            ('iva', 'IVA', 120, 'e'),
            ('total', 'TOTAL', 140, 'e'),
        ]
        resumen = 'Ventas por período: total $ 0,00 | comprobantes: 0 | períodos: 0'
    else:
        spec = [
            ('periodo', 'PERÍODO', 170, 'w'),
            ('cantidad', 'CANT.', 70, 'e'),
            ('neto', 'NETO', 120, 'e'),
            ('iva', 'IVA', 120, 'e'),
            ('total', 'TOTAL', 140, 'e'),
        ]
        resumen = 'Total facturado: $ 0,00 | Comprobantes: 0'
    self.fac_rep_export_headers = [title for _, title, _, _ in spec]
    self.fac_rep_tree.configure(columns=[c for c, _, _, _ in spec])
    for col, title, width, anchor in spec:
        self.fac_rep_tree.heading(col, text=title)
        self.fac_rep_tree.column(col, width=width, anchor=anchor, stretch=True)
    for iid in self.fac_rep_tree.get_children():
        self.fac_rep_tree.delete(iid)
    self.fac_rep_resumen_var.set(resumen)


def _fac_rep_metricas_registro(self, rec):
    sig = self._fac_rep_record_signature(rec)
    cache = getattr(self, '_fac_rep_metricas_cache', None)
    if not isinstance(cache, dict):
        cache = {}
        try:
            self._fac_rep_metricas_cache = cache
        except Exception:
            pass
    cached = cache.get(sig)
    if isinstance(cached, dict):
        return dict(cached)
    fecha_dt = parse_fecha_ddmmyyyy(str(rec.get('fecha', '') or ''))
    if not fecha_dt:
        return None
    tipo = str(rec.get('tipo', '') or '').strip()
    tipo_low = tipo.lower()
    signo = -1.0 if ('nota de crédito' in tipo_low or 'nota de credito' in tipo_low) else 1.0
    costos = rec.get('costos') if isinstance(rec.get('costos'), dict) else {}
    venta_neta = safe_float(costos.get('venta_neta', rec.get('neto', rec.get('total', 0)))) * signo
    costo_total = safe_float(costos.get('costo_total', 0)) * signo
    margen = safe_float(costos.get('margen_estimado', venta_neta - costo_total)) * signo if costos else (venta_neta - costo_total)
    if costos:
        margen = safe_float(costos.get('margen_estimado', 0)) * signo
        if abs(margen) < 1e-9 and (venta_neta or costo_total):
            margen = venta_neta - costo_total
    margen_pct = (margen / venta_neta * 100.0) if abs(venta_neta) > 1e-9 else 0.0
    out = {
        'fecha_dt': fecha_dt,
        'fecha': str(rec.get('fecha', '') or ''),
        'tipo': tipo,
        'numero': f"{str(rec.get('pto_vta', '') or '').zfill(4)}-{str(rec.get('nro', '') or '').zfill(8)}",
        'cliente': str(rec.get('cliente', '') or '').strip() or 'CONSUMIDOR FINAL',
        'signo': signo,
        'venta_neta': venta_neta,
        'costo_total': costo_total,
        'margen': margen,
        'margen_pct': margen_pct,
        'items': list(rec.get('items') or []),
        'costos_detalle': list(costos.get('detalle') or []),
    }
    try:
        cache[sig] = dict(out)
    except Exception:
        pass
    return out

def _fac_rep_generar_click(self):
    """Wrapper explícito para el botón Generar."""
    try:
        data = self._fac_rep_data_source()
        total_regs = len(data.get("consumidor_final", []) or []) + sum(len(v or []) for v in (data.get("clientes", {}) or {}).values())
        log_event("REPORTES_FACTURACION", "Click en Generar reporte", detalle=f"Registros detectados={total_regs}")
    except Exception:
        pass
    try:
        self._fac_rep_generar(False)
    except Exception as e:
        try:
            log_exception("REPORTES_FACTURACION", "REPORTE_FACTURACION_CLICK_ERROR", e, detalle="Error en callback del botón Generar")
        except Exception:
            pass
        try:
            messagebox.showerror("Reportes", f"No se pudo ejecutar el botón Generar.\n\n{e}")
        except Exception:
            pass

def _fac_rep_generar(self, silent: bool = False):
    if not hasattr(self, "fac_rep_tree"):
        try:
            log_event("REPORTES_FACTURACION", "Reporte no generado", detalle="No existe fac_rep_tree en la instancia")
        except Exception:
            pass
        if not silent:
            messagebox.showwarning("Reportes", "La grilla del reporte no está disponible todavía.")
        return

    try:
        vista = (getattr(self, 'fac_rep_vista_var', tk.StringVar(value='Facturación')).get() or 'Facturación').strip()
        tipo = (self.fac_rep_tipo_var.get() or "Mensual").strip()
        year_sel = (self.fac_rep_anio_var.get() or "").strip()
        recs = self._fac_rep_get_records()
        try:
            log_event("REPORTES_FACTURACION", "Inicio generación reporte", detalle=f"Vista={vista} | Tipo={tipo} | Registros filtrados={len(recs)}")
        except Exception:
            pass

        self._fac_rep_configure_tree()
        self.fac_rep_export_rows = []

        norm = []
        descartados = 0
        for r in recs:
            d = parse_fecha_ddmmyyyy(r.get("fecha", ""))
            if not d:
                descartados += 1
                continue
            metricas = self._fac_rep_metricas_registro(r) or {}
            signo = safe_float(metricas.get('signo', 1)) or 1.0
            total = safe_float(r.get("total", 0))
            neto = r.get("neto", None)
            iva = r.get("iva", None)
            neto_v = safe_float(neto) if neto is not None else None
            iva_v = safe_float(iva) if iva is not None else None
            neto_signed = (neto_v * signo) if neto_v is not None else safe_float(metricas.get('venta_neta', 0))
            iva_signed = (iva_v * signo) if iva_v is not None else (safe_float(total) * signo - neto_signed)
            total_signed = safe_float(total) * signo
            detalle_items = list(metricas.get('costos_detalle') or [])
            if not detalle_items:
                detalle_items = list(metricas.get('items') or [])
            unidades = 0.0
            for det in detalle_items:
                unidades += safe_float(det.get('qty', det.get('cantidad', 0))) * signo
            norm.append({
                "fecha_dt": d,
                "total": total,
                "neto": neto_v,
                "iva": iva_v,
                "total_signed": total_signed,
                "neto_signed": neto_signed,
                "iva_signed": iva_signed,
                "signo": signo,
                "cliente": str(metricas.get('cliente', r.get('cliente', '') or 'CONSUMIDOR FINAL') or 'CONSUMIDOR FINAL'),
                "items_count": len(detalle_items),
                "unidades": unidades,
                "metricas": metricas,
                "record": r,
            })

        if year_sel.isdigit():
            y = int(year_sel)
            norm = [x for x in norm if x["fecha_dt"].year == y]

        meses = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
        grupos = {}

        def add_to_group(k, label, row):
            g = grupos.setdefault(k, {
                "label": label,
                "cant": 0,
                "total": 0.0,
                "neto_vals": [],
                "iva_vals": [],
                "venta": 0.0,
                "costo": 0.0,
                "margen": 0.0,
                "ventas_total": 0.0,
                "ventas_neto": 0.0,
                "ventas_iva": 0.0,
                "ventas_unidades": 0.0,
                "clientes": set(),
            })
            g["cant"] += 1
            g["total"] += row["total"]
            if row["neto"] is not None:
                g["neto_vals"].append(row["neto"])
            if row["iva"] is not None:
                g["iva_vals"].append(row["iva"])
            metricas = row.get('metricas') or {}
            g['venta'] += safe_float(metricas.get('venta_neta', 0))
            g['costo'] += safe_float(metricas.get('costo_total', 0))
            g['margen'] += safe_float(metricas.get('margen', 0))
            g['ventas_total'] += safe_float(row.get('total_signed', 0))
            g['ventas_neto'] += safe_float(row.get('neto_signed', 0))
            g['ventas_iva'] += safe_float(row.get('iva_signed', 0))
            g['ventas_unidades'] += safe_float(row.get('unidades', 0))
            cliente_lbl = str(row.get('cliente', '') or '').strip() or 'CONSUMIDOR FINAL'
            if cliente_lbl:
                g['clientes'].add(cliente_lbl)

        if tipo == "Mensual":
            for row in norm:
                d = row["fecha_dt"]
                k = (d.year, d.month)
                label = f"{meses[d.month-1]} {d.year}"
                add_to_group(k, label, row)
            orden = sorted(grupos.keys())
        elif tipo == "Semestral":
            for row in norm:
                d = row["fecha_dt"]
                sem = 1 if d.month <= 6 else 2
                k = (d.year, sem)
                label = f"{sem}° semestre {d.year}"
                add_to_group(k, label, row)
            orden = sorted(grupos.keys())
        else:
            for row in norm:
                d = row["fecha_dt"]
                k = d.year
                label = str(d.year)
                add_to_group(k, label, row)
            orden = sorted(grupos.keys())

        total_general = 0.0
        cant_general = 0
        total_venta = 0.0
        total_costo = 0.0
        total_margen = 0.0

        if vista == 'Facturación':
            for k in orden:
                g = grupos[k]
                cant = g["cant"]
                total = g["total"]
                total_general += total
                cant_general += cant
                neto_txt = "-"
                iva_txt = "-"
                if g["neto_vals"] and len(g["neto_vals"]) == cant:
                    neto_txt = "$ " + fmt_money_es(sum(g["neto_vals"]))
                if g["iva_vals"] and len(g["iva_vals"]) == cant:
                    iva_txt = "$ " + fmt_money_es(sum(g["iva_vals"]))
                row_vals = (g["label"], str(cant), neto_txt, iva_txt, "$ " + fmt_money_es(total))
                self.fac_rep_tree.insert("", "end", values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            self.fac_rep_resumen_var.set(f"Total facturado: $ {fmt_money_es(total_general)} | Comprobantes: {cant_general}")
            detalle_ok = f"Vista={vista} | Tipo={tipo} | Filtrados={len(recs)} | Válidos={len(norm)} | Descartados={descartados} | Grupos={len(orden)} | Total={total_general:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nPeríodos: {len(orden)}\nComprobantes: {cant_general}\nTotal: $ {fmt_money_es(total_general)}"
        elif vista == 'Rentabilidad por período':
            for k in orden:
                g = grupos[k]
                venta = g['venta']
                costo = g['costo']
                margen = g['margen']
                margen_pct = (margen / venta * 100.0) if abs(venta) > 1e-9 else 0.0
                cant_general += g['cant']
                total_venta += venta
                total_costo += costo
                total_margen += margen
                row_vals = (g['label'], str(g['cant']), '$ ' + fmt_money_es(venta), '$ ' + fmt_money_es(costo), '$ ' + fmt_money_es(margen), f"{margen_pct:.2f}%")
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            total_pct = (total_margen / total_venta * 100.0) if abs(total_venta) > 1e-9 else 0.0
            self.fac_rep_resumen_var.set(f"Rentabilidad por período: venta $ {fmt_money_es(total_venta)} | costo $ {fmt_money_es(total_costo)} | margen $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)")
            detalle_ok = f"Vista={vista} | Tipo={tipo} | Filtrados={len(recs)} | Válidos={len(norm)} | Descartados={descartados} | Grupos={len(orden)} | Margen={total_margen:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nPeríodos: {len(orden)}\nComprobantes: {cant_general}\nMargen: $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)"
        elif vista == 'Rentabilidad por factura':
            rows = []
            for row in norm:
                metricas = row.get('metricas')
                if metricas:
                    rows.append(metricas)
            rows.sort(key=lambda x: (x['fecha_dt'], x['numero']))
            for item in rows:
                total_venta += safe_float(item.get('venta_neta', 0))
                total_costo += safe_float(item.get('costo_total', 0))
                total_margen += safe_float(item.get('margen', 0))
                cant_general += 1
                row_vals = (item['fecha'], item['tipo'], item['numero'], item['cliente'], '$ ' + fmt_money_es(item['venta_neta']), '$ ' + fmt_money_es(item['costo_total']), '$ ' + fmt_money_es(item['margen']), f"{safe_float(item['margen_pct']):.2f}%")
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            total_pct = (total_margen / total_venta * 100.0) if abs(total_venta) > 1e-9 else 0.0
            self.fac_rep_resumen_var.set(f"Rentabilidad por factura: venta $ {fmt_money_es(total_venta)} | costo $ {fmt_money_es(total_costo)} | margen $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)")
            detalle_ok = f"Vista={vista} | Filtrados={len(recs)} | Válidos={len(rows)} | Descartados={descartados} | Margen={total_margen:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nComprobantes: {cant_general}\nMargen: $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)"
        elif vista == 'Ventas por cliente':
            ag = {}
            total_total = 0.0
            total_cbtes = 0
            for row in norm:
                cliente = str(row.get('cliente', '') or '').strip() or 'CONSUMIDOR FINAL'
                g = ag.setdefault(cliente, {'cliente': cliente, 'cantidad': 0, 'unidades': 0.0, 'neto': 0.0, 'iva': 0.0, 'total': 0.0})
                g['cantidad'] += 1
                g['unidades'] += safe_float(row.get('unidades', 0))
                g['neto'] += safe_float(row.get('neto_signed', 0))
                g['iva'] += safe_float(row.get('iva_signed', 0))
                g['total'] += safe_float(row.get('total_signed', 0))
            rows = sorted(ag.values(), key=lambda x: (-safe_float(x['total']), x['cliente']))
            for item in rows:
                total_cbtes += int(item.get('cantidad', 0) or 0)
                total_total += safe_float(item.get('total', 0))
                cant_general += 1
                row_vals = (item['cliente'], str(int(item['cantidad'])), f"{safe_float(item['unidades']):.2f}", '$ ' + fmt_money_es(item['neto']), '$ ' + fmt_money_es(item['iva']), '$ ' + fmt_money_es(item['total']))
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            self.fac_rep_resumen_var.set(f"Ventas por cliente: total $ {fmt_money_es(total_total)} | comprobantes: {total_cbtes} | clientes: {cant_general}")
            detalle_ok = f"Vista={vista} | Filtrados={len(recs)} | Clientes={cant_general} | Descartados={descartados} | Total={total_total:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nClientes: {cant_general}\nComprobantes: {total_cbtes}\nTotal: $ {fmt_money_es(total_total)}"
        elif vista == 'Ventas por producto':
            ag = {}
            total_total = 0.0
            total_unidades = 0.0
            for row in norm:
                rec = row.get('record') or {}
                metricas = row.get('metricas') or {}
                items_src = list(rec.get('items') or metricas.get('items') or [])
                rec_id = int(rec.get('id') or 0)
                signo = safe_float(row.get('signo', 1)) or 1.0
                iva_general = safe_float(rec.get('iva_pct', 0))
                for det in items_src:
                    codigo = str(det.get('codigo', '') or '').strip()
                    descripcion = str(det.get('desc', '') or det.get('descripcion', '') or '').strip()
                    clave = (int(det.get('producto_id') or 0), codigo, descripcion)
                    g = ag.setdefault(clave, {'codigo': codigo, 'descripcion': descripcion, 'cantidad': 0.0, 'neto': 0.0, 'iva': 0.0, 'total': 0.0, 'comprobantes': set()})
                    qty_base = safe_float(det.get('qty', det.get('cantidad', 0)))
                    unit_base = safe_float(det.get('unit', det.get('precio_unitario', 0)))
                    neto_base = qty_base * unit_base
                    iva_pct = det.get('iva_pct', None)
                    iva_line = neto_base * (safe_float(iva_pct) if iva_pct not in (None, '') else iva_general) / 100.0
                    total_line = neto_base + iva_line
                    g['cantidad'] += qty_base * signo
                    g['neto'] += neto_base * signo
                    g['iva'] += iva_line * signo
                    g['total'] += total_line * signo
                    if rec_id > 0:
                        g['comprobantes'].add(rec_id)
            rows = sorted(ag.values(), key=lambda x: (-safe_float(x['total']), x['descripcion']))
            for item in rows:
                total_unidades += safe_float(item.get('cantidad', 0))
                total_total += safe_float(item.get('total', 0))
                cant_general += 1
                cbtes = len(item.get('comprobantes') or set())
                row_vals = (item['codigo'], item['descripcion'], f"{safe_float(item['cantidad']):.2f}", '$ ' + fmt_money_es(item['neto']), '$ ' + fmt_money_es(item['iva']), '$ ' + fmt_money_es(item['total']), str(cbtes))
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            self.fac_rep_resumen_var.set(f"Ventas por producto: total $ {fmt_money_es(total_total)} | unidades: {total_unidades:.2f} | productos: {cant_general}")
            detalle_ok = f"Vista={vista} | Filtrados={len(recs)} | Productos={cant_general} | Descartados={descartados} | Total={total_total:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nProductos: {cant_general}\nUnidades: {total_unidades:.2f}\nTotal: $ {fmt_money_es(total_total)}"
        elif vista == 'Ventas por período':
            total_total = 0.0
            for k in orden:
                g = grupos[k]
                clientes = len(g.get('clientes') or set())
                cant = int(g.get('cant', 0) or 0)
                unidades = safe_float(g.get('ventas_unidades', 0))
                neto = safe_float(g.get('ventas_neto', 0))
                iva = safe_float(g.get('ventas_iva', 0))
                total = safe_float(g.get('ventas_total', 0))
                cant_general += cant
                total_total += total
                row_vals = (g['label'], str(cant), str(clientes), f"{unidades:.2f}", '$ ' + fmt_money_es(neto), '$ ' + fmt_money_es(iva), '$ ' + fmt_money_es(total))
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            self.fac_rep_resumen_var.set(f"Ventas por período: total $ {fmt_money_es(total_total)} | comprobantes: {cant_general} | períodos: {len(orden)}")
            detalle_ok = f"Vista={vista} | Tipo={tipo} | Filtrados={len(recs)} | Válidos={len(norm)} | Descartados={descartados} | Grupos={len(orden)} | Total={total_total:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nPeríodos: {len(orden)}\nComprobantes: {cant_general}\nTotal: $ {fmt_money_es(total_total)}"
        else:
            ag = {}
            for row in norm:
                metricas = row.get('metricas') or {}
                detalle = list(metricas.get('costos_detalle') or [])
                if not detalle:
                    detalle = list(metricas.get('items') or [])
                signo = -1.0 if ('nota de crédito' in str(metricas.get('tipo', '')).lower() or 'nota de credito' in str(metricas.get('tipo', '')).lower()) else 1.0
                for det in detalle:
                    codigo = str(det.get('codigo', '') or '').strip()
                    descripcion = str(det.get('descripcion', '') or det.get('desc', '') or '').strip()
                    clave = (int(det.get('producto_id') or 0), codigo, descripcion)
                    g = ag.setdefault(clave, {'codigo': codigo, 'descripcion': descripcion, 'cantidad': 0.0, 'venta': 0.0, 'costo': 0.0, 'margen': 0.0})
                    qty_base = safe_float(det.get('qty', det.get('cantidad', 0)))
                    venta_base = safe_float(det.get('venta_neta', 0))
                    if abs(venta_base) < 1e-9:
                        venta_base = safe_float(det.get('precio_unitario', det.get('unit', 0))) * qty_base
                    costo_base = safe_float(det.get('costo_total', 0))
                    margen_base = safe_float(det.get('margen_estimado', venta_base - costo_base)) if det.get('margen_estimado') is not None else (venta_base - costo_base)
                    g['cantidad'] += qty_base * signo
                    g['venta'] += venta_base * signo
                    g['costo'] += costo_base * signo
                    g['margen'] += margen_base * signo
            rows = sorted(ag.values(), key=lambda x: (-x['margen'], x['descripcion']))
            for item in rows:
                total_venta += safe_float(item.get('venta', 0))
                total_costo += safe_float(item.get('costo', 0))
                total_margen += safe_float(item.get('margen', 0))
                margen_pct = (safe_float(item.get('margen', 0)) / safe_float(item.get('venta', 0)) * 100.0) if abs(safe_float(item.get('venta', 0))) > 1e-9 else 0.0
                cant_general += 1
                row_vals = (item['codigo'], item['descripcion'], f"{safe_float(item['cantidad']):.2f}", '$ ' + fmt_money_es(item['venta']), '$ ' + fmt_money_es(item['costo']), '$ ' + fmt_money_es(item['margen']), f"{margen_pct:.2f}%")
                self.fac_rep_tree.insert('', 'end', values=row_vals)
                self.fac_rep_export_rows.append(row_vals)
            total_pct = (total_margen / total_venta * 100.0) if abs(total_venta) > 1e-9 else 0.0
            self.fac_rep_resumen_var.set(f"Rentabilidad por producto: venta $ {fmt_money_es(total_venta)} | costo $ {fmt_money_es(total_costo)} | margen $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)")
            detalle_ok = f"Vista={vista} | Filtrados={len(recs)} | Productos={cant_general} | Descartados={descartados} | Margen={total_margen:.2f}"
            ok_msg = f"Reporte generado correctamente.\n\nProductos: {cant_general}\nMargen: $ {fmt_money_es(total_margen)} ({total_pct:.2f}%)"

        try:
            self.fac_rep_tree.update_idletasks()
        except Exception:
            pass

        try:
            log_event("REPORTES_FACTURACION", "Reporte procesado", detalle=detalle_ok)
        except Exception:
            pass

        if not silent:
            if not recs:
                messagebox.showinfo("Reportes", "No hay comprobantes guardados para generar el reporte.")
            elif not self.fac_rep_export_rows:
                filt = f" para el año {year_sel}" if year_sel and year_sel != 'Todos' else ""
                extra = f"\n\nRegistros con fecha inválida: {descartados}" if descartados else ""
                messagebox.showinfo("Reportes", f"No hay datos para el filtro seleccionado{filt}.{extra}")
            else:
                messagebox.showinfo("Reportes", ok_msg)
    except Exception as e:
        try:
            log_exception("REPORTES_FACTURACION", "REPORTE_FACTURACION_ERROR", e, detalle="Error al generar reporte de facturación/rentabilidad")
        except Exception:
            pass
        if not silent:
            messagebox.showerror("Reportes", f"No se pudo generar el reporte.\n\n{e}")
def _fac_rep_export_excel(self):
    """Guarda el reporte actualmente mostrado a Excel dentro de la carpeta del programa."""
    if not hasattr(self, "fac_rep_tree"):
        return

    rows = list(getattr(self, 'fac_rep_export_rows', []) or [])
    if not rows:
        for iid in self.fac_rep_tree.get_children():
            rows.append(self.fac_rep_tree.item(iid, "values"))

    if not rows:
        messagebox.showwarning("Reportes", "No hay datos para exportar.")
        return

    try:
        vista = (getattr(self, 'fac_rep_vista_var', tk.StringVar(value='Facturación')).get() or 'Facturación').strip()
    except Exception:
        vista = 'Facturación'
    try:
        tipo = (self.fac_rep_tipo_var.get() or "Mensual").strip()
    except Exception:
        tipo = "Mensual"

    if vista == 'Facturación':
        subcarpeta = 'FACTURACION'
    elif vista == 'Rentabilidad por período':
        subcarpeta = 'RENTABILIDAD_PERIODOS'
    elif vista == 'Rentabilidad por factura':
        subcarpeta = 'RENTABILIDAD_FACTURAS'
    elif vista == 'Rentabilidad por producto':
        subcarpeta = 'RENTABILIDAD_PRODUCTOS'
    elif vista == 'Ventas por cliente':
        subcarpeta = 'VENTAS_CLIENTES'
    elif vista == 'Ventas por producto':
        subcarpeta = 'VENTAS_PRODUCTOS'
    else:
        subcarpeta = 'VENTAS_PERIODOS'

    carpeta_reportes = os.path.join(BASE_DIR, 'REPORTES', subcarpeta)
    try:
        os.makedirs(carpeta_reportes, exist_ok=True)
    except Exception:
        carpeta_reportes = os.path.join(os.getcwd(), 'REPORTES', subcarpeta)
        os.makedirs(carpeta_reportes, exist_ok=True)

    def _safe_name(s: str) -> str:
        s = (s or '').strip().replace(' ', '_')
        s = re.sub(r'[^A-Za-z0-9_\-]', '', s)
        return s or 'Todos'

    try:
        cliente_sel = _safe_name(self.fac_rep_cliente_var.get())
    except Exception:
        cliente_sel = 'Todos'
    try:
        year_sel = (self.fac_rep_anio_var.get() or '').strip()
    except Exception:
        year_sel = ''

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    vista_slug = _safe_name(vista.lower().replace('por ', '').replace('ó', 'o').replace('á', 'a').replace('í', 'i'))
    tipo_slug = 'mensual' if tipo == 'Mensual' else ('semestral' if tipo == 'Semestral' else 'anual')
    extra = f'_{tipo_slug}' if vista in ('Facturación', 'Rentabilidad por período', 'Ventas por período') else ''
    extra_year = f'_{year_sel}' if year_sel and year_sel != 'Todos' else ''
    fname = f'reporte_{vista_slug}{extra}{extra_year}_{cliente_sel}_{ts}.xlsx'
    filepath = os.path.join(carpeta_reportes, fname)

    try:
        wb = Workbook()
        ws = wb.active
        ws.title = 'Reporte'
        headers = list(getattr(self, 'fac_rep_export_headers', []) or [])
        if not headers:
            headers = [self.fac_rep_tree.heading(col, 'text') for col in self.fac_rep_tree['columns']]
        ws.append(headers)
        for r in rows:
            ws.append(list(r))
        wb.save(filepath)
        messagebox.showinfo('Reportes', 'Reporte guardado en:\n\n' + filepath)
    except Exception as e:
        messagebox.showerror('Reportes', f'No se pudo guardar el reporte:\n\n{e}')


def _fac_ft_parse_rango(self, parent=None):
    desde_txt = ''
    hasta_txt = ''
    try:
        desde_txt = str(getattr(self, 'fac_ft_desde_var', tk.StringVar(value='')).get() or '').strip()
    except Exception:
        desde_txt = ''
    try:
        hasta_txt = str(getattr(self, 'fac_ft_hasta_var', tk.StringVar(value='')).get() or '').strip()
    except Exception:
        hasta_txt = ''

    desde = parse_fecha_ddmmyyyy(desde_txt) if desde_txt else None
    hasta = parse_fecha_ddmmyyyy(hasta_txt) if hasta_txt else None
    if desde_txt and not desde:
        if parent is not None:
            messagebox.showwarning('Reportes fiscales / técnicos', 'La fecha desde debe estar en formato DD/MM/AAAA.', parent=parent)
        return None
    if hasta_txt and not hasta:
        if parent is not None:
            messagebox.showwarning('Reportes fiscales / técnicos', 'La fecha hasta debe estar en formato DD/MM/AAAA.', parent=parent)
        return None
    if desde and hasta and desde > hasta:
        if parent is not None:
            messagebox.showwarning('Reportes fiscales / técnicos', 'La fecha desde no puede ser mayor que la fecha hasta.', parent=parent)
        return None
    return {'desde': desde, 'hasta': hasta, 'desde_txt': desde_txt, 'hasta_txt': hasta_txt}


def _fac_ft_get_records(self):
    data = self._fac_rep_data_source()
    try:
        cliente_sel = str(getattr(self, 'fac_ft_cliente_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos'
    except Exception:
        cliente_sel = 'Todos'

    recs = []
    if cliente_sel == 'Todos':
        recs += list((data.get('consumidor_final', []) or []))
        for lst in (data.get('clientes', {}) or {}).values():
            recs += list(lst or [])
        return recs

    if cliente_sel.upper() == 'CONSUMIDOR FINAL':
        return list((data.get('consumidor_final', []) or []))

    c = next((c for c in (getattr(self, 'clientes', []) or []) if c.get('nombre', '') == cliente_sel), None)
    key = self._fact_cliente_storage_key(c or {'nombre': cliente_sel}, ensure=False)
    if not key:
        return []
    return list(((data.get('clientes', {}) or {}).get(key, []) or []))


def _fac_ft_records_norm(self, parent=None):
    rango = self._fac_ft_parse_rango(parent=parent)
    if rango is None:
        return None
    desde = rango.get('desde')
    hasta = rango.get('hasta')

    rows = []
    descartados = 0
    for rec in self._fac_ft_get_records():
        fecha_dt = parse_fecha_ddmmyyyy(str(rec.get('fecha', '') or ''))
        if not fecha_dt:
            descartados += 1
            continue
        if desde and fecha_dt < desde:
            continue
        if hasta and fecha_dt > hasta:
            continue
        metricas = self._fac_rep_metricas_registro(rec) or {}
        signo = safe_float(metricas.get('signo', 1)) or 1.0
        total = safe_float(rec.get('total', 0))
        neto_v = rec.get('neto', None)
        iva_v = rec.get('iva', None)
        neto_signed = (safe_float(neto_v) * signo) if neto_v is not None else safe_float(metricas.get('venta_neta', 0))
        iva_signed = (safe_float(iva_v) * signo) if iva_v is not None else (safe_float(total) * signo - neto_signed)
        total_signed = safe_float(total) * signo
        tipo = str(rec.get('tipo', '') or '').strip()
        numero = f"{str(rec.get('pto_vta', '') or '').zfill(4)}-{str(rec.get('nro', '') or '').zfill(8)}"
        cliente = str(metricas.get('cliente', rec.get('cliente', '') or 'CONSUMIDOR FINAL') or 'CONSUMIDOR FINAL')
        sync_estado = str(rec.get('afip_sync_estado', '') or '').strip().upper()
        if not sync_estado:
            sync_estado = 'PENDIENTE' if bool(rec.get('afip_sync_pending', False)) else ''
        resultado = str(rec.get('afip_resultado', '') or '').strip().upper()
        estado = str(rec.get('estado', '') or '').strip().upper()
        cae = str(rec.get('cae', '') or '').strip()
        if cae:
            bucket = 'AUTORIZADO'
        elif 'RECH' in estado or resultado == 'R':
            bucket = 'RECHAZADO'
        elif bool(rec.get('afip_sync_pending', False)) or 'PEND' in estado or sync_estado in ('PENDIENTE', 'ERROR'):
            bucket = 'PENDIENTE'
        else:
            bucket = 'SIN_CAE'
        rows.append({
            'fecha_dt': fecha_dt,
            'fecha': str(rec.get('fecha', '') or ''),
            'tipo': tipo,
            'numero': numero,
            'cliente': cliente,
            'neto': neto_signed,
            'iva': iva_signed,
            'total': total_signed,
            'estado_bucket': bucket,
            'estado': estado or bucket,
            'sync_estado': sync_estado or '-',
            'resultado': resultado or '-',
            'cae': cae or '-',
            'reconciliacion': str(rec.get('afip_reconciliacion_estado', '') or '-'),
            'observaciones': list(rec.get('afip_observaciones') or []),
            'eventos': list(rec.get('afip_eventos') or []),
            'iva_detalle': list(rec.get('iva_detalle') or []),
            'iva_pct': safe_float(rec.get('iva_pct', 0)),
            'record': rec,
        })
    rows.sort(key=lambda x: (x.get('fecha_dt'), x.get('numero')), reverse=True)
    return {'rows': rows, 'descartados': descartados, 'rango': rango}


def _fac_ft_clear_tree(self, tree):
    try:
        tree.delete(*tree.get_children())
    except Exception:
        pass


def _fac_ft_config_tree(self, tree, spec):
    cols = [c[0] for c in spec]
    tree.configure(columns=cols)
    for col in cols:
        tree.heading(col, text='')
        tree.column(col, width=80, anchor='w')
    for col, txt, width, anc in spec:
        tree.heading(col, text=txt)
        tree.column(col, width=width, anchor=anc, stretch=(col == cols[-1]))


def _fac_ft_render_resumen(self, silent=True):
    data = self._fac_ft_records_norm(parent=getattr(self, 'fac_ft_win', None))
    if data is None:
        return
    tree = getattr(self, 'fac_ft_tree_resumen', None)
    if tree is None:
        return
    self._fac_ft_clear_tree(tree)
    ag = {}
    total_cbtes = 0
    total_neto = 0.0
    total_iva = 0.0
    total_total = 0.0
    for row in data.get('rows', []):
        tipo = row.get('tipo') or '(sin tipo)'
        g = ag.setdefault(tipo, {'tipo': tipo, 'cbtes': 0, 'neto': 0.0, 'iva': 0.0, 'total': 0.0, 'aut': 0, 'pen': 0, 'rej': 0, 'sin': 0})
        g['cbtes'] += 1
        g['neto'] += safe_float(row.get('neto', 0))
        g['iva'] += safe_float(row.get('iva', 0))
        g['total'] += safe_float(row.get('total', 0))
        bucket = row.get('estado_bucket', '')
        if bucket == 'AUTORIZADO':
            g['aut'] += 1
        elif bucket == 'RECHAZADO':
            g['rej'] += 1
        elif bucket == 'PENDIENTE':
            g['pen'] += 1
        else:
            g['sin'] += 1
    rows_export = []
    for item in sorted(ag.values(), key=lambda x: (-safe_float(x['total']), x['tipo'])):
        total_cbtes += int(item.get('cbtes', 0) or 0)
        total_neto += safe_float(item.get('neto', 0))
        total_iva += safe_float(item.get('iva', 0))
        total_total += safe_float(item.get('total', 0))
        vals = (
            item['tipo'],
            str(int(item['cbtes'])),
            '$ ' + fmt_money_es(item['neto']),
            '$ ' + fmt_money_es(item['iva']),
            '$ ' + fmt_money_es(item['total']),
            str(int(item['aut'])),
            str(int(item['pen'])),
            str(int(item['rej'])),
            str(int(item['sin'])),
        )
        tree.insert('', 'end', values=vals)
        rows_export.append(vals)
    self.fac_ft_export_headers = ['TIPO', 'CBTES', 'NETO', 'IVA', 'TOTAL', 'AUTORIZADOS', 'PENDIENTES', 'RECHAZADOS', 'SIN CAE']
    self.fac_ft_export_rows = rows_export
    self.fac_ft_export_slug = 'resumen_fiscal'
    self.fac_ft_resumen_var.set(f"Resumen fiscal: comprobantes {total_cbtes} | neto $ {fmt_money_es(total_neto)} | IVA $ {fmt_money_es(total_iva)} | total $ {fmt_money_es(total_total)}")
    if (not silent) and (not rows_export):
        messagebox.showinfo('Reportes fiscales / técnicos', 'No hay comprobantes para el filtro seleccionado.', parent=getattr(self, 'fac_ft_win', None))


def _fac_ft_render_iva(self, silent=True):
    data = self._fac_ft_records_norm(parent=getattr(self, 'fac_ft_win', None))
    if data is None:
        return
    tree = getattr(self, 'fac_ft_tree_iva', None)
    if tree is None:
        return
    self._fac_ft_clear_tree(tree)
    ag = {}
    total_base = 0.0
    total_iva = 0.0
    total_total = 0.0
    for row in data.get('rows', []):
        detalle = list(row.get('iva_detalle') or [])
        if not detalle:
            detalle = [{'pct': safe_float(row.get('iva_pct', 0)), 'base': safe_float(row.get('neto', 0)), 'importe': safe_float(row.get('iva', 0))}]
        for det in detalle:
            pct = safe_float(det.get('pct', det.get('iva_pct', 0)))
            base = safe_float(det.get('base', det.get('neto', 0)))
            imp = safe_float(det.get('importe', det.get('iva', 0)))
            g = ag.setdefault(pct, {'pct': pct, 'base': 0.0, 'iva': 0.0, 'total': 0.0, 'cbtes': 0})
            g['base'] += base
            g['iva'] += imp
            g['total'] += base + imp
            g['cbtes'] += 1
    rows_export = []
    for pct in sorted(ag.keys()):
        item = ag[pct]
        total_base += safe_float(item.get('base', 0))
        total_iva += safe_float(item.get('iva', 0))
        total_total += safe_float(item.get('total', 0))
        vals = (
            f"{safe_float(item.get('pct', 0)):.2f}%",
            '$ ' + fmt_money_es(item.get('base', 0)),
            '$ ' + fmt_money_es(item.get('iva', 0)),
            '$ ' + fmt_money_es(item.get('total', 0)),
            str(int(item.get('cbtes', 0) or 0)),
        )
        tree.insert('', 'end', values=vals)
        rows_export.append(vals)
    self.fac_ft_export_headers = ['ALÍCUOTA', 'BASE IMPONIBLE', 'IVA', 'TOTAL', 'REGISTROS']
    self.fac_ft_export_rows = rows_export
    self.fac_ft_export_slug = 'iva_alicuotas'
    self.fac_ft_resumen_var.set(f"IVA por alícuota: base $ {fmt_money_es(total_base)} | IVA $ {fmt_money_es(total_iva)} | total $ {fmt_money_es(total_total)}")
    if (not silent) and (not rows_export):
        messagebox.showinfo('Reportes fiscales / técnicos', 'No hay detalle de IVA para el filtro seleccionado.', parent=getattr(self, 'fac_ft_win', None))


def _fac_ft_render_estado_afip(self, silent=True):
    data = self._fac_ft_records_norm(parent=getattr(self, 'fac_ft_win', None))
    if data is None:
        return
    tree = getattr(self, 'fac_ft_tree_estado', None)
    if tree is None:
        return
    self._fac_ft_clear_tree(tree)
    rows_export = []
    autorizados = 0
    pendientes = 0
    rechazados = 0
    for row in data.get('rows', []):
        bucket = row.get('estado_bucket', '')
        if bucket == 'AUTORIZADO':
            autorizados += 1
        elif bucket == 'RECHAZADO':
            rechazados += 1
        elif bucket == 'PENDIENTE':
            pendientes += 1
        detalle_obs = len(row.get('observaciones') or [])
        detalle_evt = len(row.get('eventos') or [])
        vals = (
            row.get('fecha', ''),
            row.get('tipo', ''),
            row.get('numero', ''),
            row.get('cliente', ''),
            '$ ' + fmt_money_es(row.get('total', 0)),
            row.get('estado', ''),
            row.get('sync_estado', ''),
            row.get('resultado', ''),
            row.get('cae', ''),
            row.get('reconciliacion', ''),
            f"Obs: {detalle_obs} / Eventos: {detalle_evt}",
        )
        tree.insert('', 'end', values=vals)
        rows_export.append(vals)
    self.fac_ft_export_headers = ['FECHA', 'TIPO', 'COMPROBANTE', 'CLIENTE', 'TOTAL', 'ESTADO', 'SYNC AFIP', 'RESULTADO', 'CAE', 'RECONCILIACIÓN', 'DETALLE']
    self.fac_ft_export_rows = rows_export
    self.fac_ft_export_slug = 'estado_afip'
    self.fac_ft_resumen_var.set(f"Estado AFIP: autorizados {autorizados} | pendientes {pendientes} | rechazados {rechazados} | total registros {len(rows_export)}")
    if (not silent) and (not rows_export):
        messagebox.showinfo('Reportes fiscales / técnicos', 'No hay comprobantes para mostrar estado AFIP.', parent=getattr(self, 'fac_ft_win', None))


def _fac_ft_render_tecnico(self, silent=True):
    tree = getattr(self, 'fac_ft_tree_tecnico', None)
    if tree is None:
        return
    self._fac_ft_clear_tree(tree)
    rows = []
    health = {}
    try:
        if hasattr(self, '_data_backend_full_health_check'):
            health = self._data_backend_full_health_check() or {}
    except Exception as exc:
        rows.append(('Backend', 'Error al leer salud backend', f'{type(exc).__name__}: {exc}'))
        health = {}
    status = health.get('status', {}) or {}
    integrity = health.get('integrity', {}) or {}
    legacy = health.get('legacy_compare', {}) or {}
    logs_summary = health.get('logs_summary', {}) or {}
    rows.extend([
        ('Backend', 'Modo configurado', str(status.get('configured_mode', '-') or '-')),
        ('Backend', 'Modo activo', str(status.get('mode', '-') or '-')),
        ('Backend', 'Driver PostgreSQL', str(status.get('postgres_driver') or 'no instalado')),
        ('Backend', 'Runtime error', str(status.get('runtime_error') or '(sin error)')),
        ('Integridad', 'Resultado general', 'OK' if integrity.get('ok') else 'Con observaciones'),
        ('Integridad', 'Chequeos', str(len(integrity.get('checks', []) or []))),
        ('Legacy', 'Comparación JSON', 'OK' if legacy.get('ok') else 'Con diferencias'),
        ('Logs', 'Archivos detectados', str(int(logs_summary.get('files', 0) or 0))),
        ('Logs', 'Tamaño total', f"{int(logs_summary.get('total_size', 0) or 0)} bytes"),
    ])
    latest = logs_summary.get('latest') or {}
    if latest:
        rows.append(('Logs', 'Último log', f"{latest.get('name', '')} | {latest.get('modified_at', '')}"))
    for idx, msg in enumerate((health.get('warnings') or []), start=1):
        rows.append(('Backend', f'Advertencia {idx}', str(msg)))
    for idx, msg in enumerate((health.get('recommendations') or []), start=1):
        rows.append(('Backend', f'Recomendación {idx}', str(msg)))
    try:
        cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else {}
    except Exception:
        cfg = {}
    rows.extend([
        ('AFIP', 'Ambiente', str(cfg.get('env', 'HOMOLOGACION') or 'HOMOLOGACION')),
        ('AFIP', 'CUIT emisor', str(cfg.get('cuit_emisor', '') or '(sin configurar)')),
        ('AFIP', 'Punto de venta', str(cfg.get('pto_vta', '') or '(sin configurar)')),
        ('AFIP', 'Modo contingencia', 'Sí' if (self._fac_modo_contingencia_activo() if hasattr(self, '_fac_modo_contingencia_activo') else False) else 'No'),
        ('AFIP', 'Certificado', 'Configurado' if str(cfg.get('cert_path', '') or '').strip() else 'Sin configurar'),
        ('AFIP', 'Clave privada', 'Configurada' if str(cfg.get('key_path', '') or '').strip() else 'Sin configurar'),
    ])
    rows_export = []
    for sec, clave, valor in rows:
        vals = (sec, clave, valor)
        tree.insert('', 'end', values=vals)
        rows_export.append(vals)
    self.fac_ft_export_headers = ['SECCIÓN', 'CLAVE', 'VALOR']
    self.fac_ft_export_rows = rows_export
    self.fac_ft_export_slug = 'resumen_tecnico'
    self.fac_ft_resumen_var.set(f"Resumen técnico: filas {len(rows_export)} | backend {'OK' if integrity.get('ok') else 'con observaciones'}")
    if (not silent) and (not rows_export):
        messagebox.showinfo('Reportes fiscales / técnicos', 'No hay datos técnicos para mostrar.', parent=getattr(self, 'fac_ft_win', None))


def _fac_ft_generar(self, silent=True):
    nb = getattr(self, 'fac_ft_nb', None)
    if nb is None:
        return
    tab_id = nb.select()
    tab_txt = str(nb.tab(tab_id, 'text') or '').strip().lower()
    if 'iva' in tab_txt:
        self._fac_ft_render_iva(silent=silent)
    elif 'estado' in tab_txt:
        self._fac_ft_render_estado_afip(silent=silent)
    elif 'técnico' in tab_txt or 'tecnico' in tab_txt:
        self._fac_ft_render_tecnico(silent=silent)
    else:
        self._fac_ft_render_resumen(silent=silent)


def _fac_ft_export_excel(self):
    rows = list(getattr(self, 'fac_ft_export_rows', []) or [])
    if not rows:
        messagebox.showwarning('Reportes fiscales / técnicos', 'No hay datos para exportar.', parent=getattr(self, 'fac_ft_win', None))
        return
    carpeta = os.path.join(BASE_DIR, 'REPORTES', 'FISCALES_TECNICOS')
    os.makedirs(carpeta, exist_ok=True)
    slug = sanitize_name(str(getattr(self, 'fac_ft_export_slug', 'reporte')).replace(' ', '_')) or 'reporte'
    cliente = 'Todos'
    try:
        cliente = sanitize_name(str(getattr(self, 'fac_ft_cliente_var', tk.StringVar(value='Todos')).get() or 'Todos').replace(' ', '_')) or 'Todos'
    except Exception:
        cliente = 'Todos'
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(carpeta, f'reporte_{slug}_{cliente}_{ts}.xlsx')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Reporte'
    headers = list(getattr(self, 'fac_ft_export_headers', []) or [])
    if not headers:
        headers = ['Columna %d' % (i + 1) for i in range(len(rows[0]))]
    ws.append(headers)
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    messagebox.showinfo('Reportes fiscales / técnicos', 'Reporte guardado en:\n\n' + path, parent=getattr(self, 'fac_ft_win', None))


def _fac_ver_reportes_fiscales_tecnicos(self):
    prev = getattr(self, 'fac_ft_win', None)
    try:
        if prev is not None and prev.winfo_exists():
            prev.lift()
            prev.focus_force()
            return
    except Exception:
        pass

    win = tk.Toplevel(self)
    win.title('Reportes fiscales y técnicos')
    win.geometry('1280x760')
    win.minsize(1040, 620)
    self.fac_ft_win = win

    cab = tk.Frame(win)
    cab.pack(fill='x', padx=10, pady=(10, 4))
    tk.Label(cab, text='PRO_09 Paso 9E - reportes fiscales y técnicos', font=('Arial', 10, 'bold'), anchor='w').pack(side='left')

    filtros = tk.LabelFrame(win, text='Filtros')
    filtros.pack(fill='x', padx=10, pady=(0, 8))
    cliente_default = 'Todos'
    try:
        cliente_default = str(getattr(self, 'fac_rep_cliente_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos'
    except Exception:
        cliente_default = 'Todos'
    self.fac_ft_cliente_var = tk.StringVar(value=cliente_default)
    self.fac_ft_desde_var = tk.StringVar(value='')
    self.fac_ft_hasta_var = tk.StringVar(value='')

    tk.Label(filtros, text='Cliente:').grid(row=0, column=0, sticky='w', padx=6, pady=4)
    self.fac_ft_cliente_combo = ttk.Combobox(filtros, textvariable=self.fac_ft_cliente_var, values=self._fac_rep_clientes_vals(), width=40, state='readonly')
    self.fac_ft_cliente_combo.grid(row=0, column=1, sticky='w', padx=6, pady=4)
    tk.Label(filtros, text='Desde:').grid(row=0, column=2, sticky='w', padx=6, pady=4)
    tk.Entry(filtros, textvariable=self.fac_ft_desde_var, width=12).grid(row=0, column=3, sticky='w', padx=6, pady=4)
    tk.Label(filtros, text='Hasta:').grid(row=0, column=4, sticky='w', padx=6, pady=4)
    tk.Entry(filtros, textvariable=self.fac_ft_hasta_var, width=12).grid(row=0, column=5, sticky='w', padx=6, pady=4)

    hoy = hoy_str()
    try:
        hdt = parse_fecha_ddmmyyyy(hoy)
        inicio_mes = hdt.replace(day=1).strftime('%d/%m/%Y') if hdt else hoy
    except Exception:
        inicio_mes = hoy
    acciones = tk.Frame(filtros)
    acciones.grid(row=1, column=0, columnspan=6, sticky='w', padx=6, pady=(0, 6))
    tk.Button(acciones, text='Este mes', command=lambda: [self.fac_ft_desde_var.set(inicio_mes), self.fac_ft_hasta_var.set(hoy), self._fac_ft_generar(True)]).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Limpiar fechas', command=lambda: [self.fac_ft_desde_var.set(''), self.fac_ft_hasta_var.set(''), self._fac_ft_generar(True)]).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Generar', command=lambda: self._fac_ft_generar(False)).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Exportar Excel', command=self._fac_ft_export_excel).pack(side='left', padx=(0, 6))
    filtros.columnconfigure(1, weight=1)

    nb = ttk.Notebook(win)
    nb.pack(fill='both', expand=True, padx=10, pady=(0, 8))
    self.fac_ft_nb = nb

    tab_res = tk.Frame(nb)
    tab_iva = tk.Frame(nb)
    tab_est = tk.Frame(nb)
    tab_tec = tk.Frame(nb)
    nb.add(tab_res, text='Resumen fiscal')
    nb.add(tab_iva, text='IVA por alícuota')
    nb.add(tab_est, text='Estado AFIP')
    nb.add(tab_tec, text='Resumen técnico')

    def _crear_tree(parent, spec):
        cont = tk.Frame(parent)
        cont.pack(fill='both', expand=True)
        tree = ttk.Treeview(cont, columns=(), show='headings')
        vsb = ttk.Scrollbar(cont, orient='vertical', command=tree.yview)
        hsb = ttk.Scrollbar(cont, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        cont.rowconfigure(0, weight=1)
        cont.columnconfigure(0, weight=1)
        self._fac_ft_config_tree(tree, spec)
        return tree

    self.fac_ft_tree_resumen = _crear_tree(tab_res, [
        ('tipo', 'TIPO', 200, 'w'), ('cbtes', 'CBTES', 70, 'e'), ('neto', 'NETO', 120, 'e'), ('iva', 'IVA', 120, 'e'),
        ('total', 'TOTAL', 120, 'e'), ('aut', 'AUTORIZ.', 90, 'e'), ('pen', 'PEND.', 90, 'e'), ('rej', 'RECH.', 90, 'e'), ('sin', 'SIN CAE', 90, 'e'),
    ])
    self.fac_ft_tree_iva = _crear_tree(tab_iva, [
        ('alicuota', 'ALÍCUOTA', 120, 'w'), ('base', 'BASE IMPONIBLE', 150, 'e'), ('iva', 'IVA', 150, 'e'), ('total', 'TOTAL', 150, 'e'), ('regs', 'REGISTROS', 100, 'e'),
    ])
    self.fac_ft_tree_estado = _crear_tree(tab_est, [
        ('fecha', 'FECHA', 90, 'w'), ('tipo', 'TIPO', 120, 'w'), ('numero', 'COMPROBANTE', 120, 'w'), ('cliente', 'CLIENTE', 220, 'w'),
        ('total', 'TOTAL', 110, 'e'), ('estado', 'ESTADO', 110, 'w'), ('sync', 'SYNC AFIP', 110, 'w'), ('resultado', 'RESULTADO', 90, 'w'),
        ('cae', 'CAE', 130, 'w'), ('recon', 'RECONCILIACIÓN', 110, 'w'), ('detalle', 'DETALLE', 160, 'w'),
    ])
    self.fac_ft_tree_tecnico = _crear_tree(tab_tec, [
        ('seccion', 'SECCIÓN', 130, 'w'), ('clave', 'CLAVE', 240, 'w'), ('valor', 'VALOR', 760, 'w'),
    ])

    pie = tk.Frame(win)
    pie.pack(fill='x', padx=10, pady=(0, 10))
    self.fac_ft_resumen_var = tk.StringVar(value='Resumen fiscal: sin datos')
    tk.Label(pie, textvariable=self.fac_ft_resumen_var, anchor='w', font=('Segoe UI', 10, 'bold')).pack(side='left')

    nb.bind('<<NotebookTabChanged>>', lambda e: self._fac_ft_generar(True))
    self.fac_ft_cliente_combo.bind('<<ComboboxSelected>>', lambda e: self._fac_ft_generar(True))
    self._fac_ft_generar(True)

def _fac_guardar_pdf_sin_cae(self):
    cli = self._fac_get_selected_cliente()
    cfg = self._afip_load_cfg()
    pto = str(cfg.get("pto_vta",""))
    data = self._fac_build_data(cli, cae="", cae_vto="", nro="SIN-CAE", pto_vta=pto)
    pdf = self._fac_pdf(cli, data)
    self._fac_store(cli, data, pdf)
    self._fac_load_hist()
    messagebox.showinfo("Factura", "PDF guardado:\n\n" + pdf)

def _afip_requests_session(self, seclevel: int = 2, verify: bool = True) -> requests.Session:
    """Crea una sesión requests con SSLContext a nivel de seguridad configurable.

    Nota: cuando verify=False (modo diagnóstico / último recurso), urllib3 intenta
    setear CERT_NONE en el contexto. Para evitar el error:
      'Cannot set verify_mode to CERT_NONE when check_hostname is enabled.'
    debemos deshabilitar check_hostname antes.
    """
    # create_urllib3_context crea un SSLContext base para urllib3/requests
    ctx = create_urllib3_context()
    try:
        # Bajar el nivel de seguridad puede ayudar con servidores que usan DH chico
        ctx.set_ciphers(f"DEFAULT@SECLEVEL={int(seclevel)}")
    except Exception:
        pass

    if not verify:
        # IMPORTANTÍSIMO: primero desactivar hostname check y recién después permitir CERT_NONE
        try:
            ctx.check_hostname = False
        except Exception:
            pass
        # No tocamos verify_mode aquí; urllib3 lo ajusta al usar verify=False.

    s = requests.Session()
    s.mount("https://", TLSAdapter(ctx))
    s.mount("http://", TLSAdapter(ctx))
    return s

def _afip_soap_post_requests(self, *, url: str, action: str, envelope: str, req_file: str, resp_file: str) -> str:
    """POST SOAP con requests, con fallback de SSL y guardado de request/response."""
    try:
        with open(os.path.join(BASE_DIR, req_file), "w", encoding="utf-8", errors="ignore") as f:
            f.write(envelope)
    except Exception:
        pass

    headers = {"Content-Type": "text/xml; charset=utf-8", "SOAPAction": action}

    last_exc = None
    # intentos: verify True (seclevel 2/1/0), luego verify False (seclevel 1/0)
    attempts = [
        (True, 2), (True, 1), (True, 0),
        (False, 1), (False, 0),
    ]
    for verify, seclevel in attempts:
        try:
            sess = self._afip_requests_session(seclevel=seclevel, verify=verify)
            r = sess.post(url, data=envelope.encode("utf-8"), headers=headers, timeout=90, verify=verify)
            txt = r.text if isinstance(r.text, str) else r.content.decode("utf-8", errors="ignore")
            try:
                with open(os.path.join(BASE_DIR, resp_file), "w", encoding="utf-8", errors="ignore") as f:
                    f.write(txt)
            except Exception:
                pass
            r.raise_for_status()
            return txt
        except Exception as e:
            last_exc = e
            # registrar SSL warning si es SSL
            try:
                if "SSL" in repr(e) or "CERTIFICATE_VERIFY_FAILED" in repr(e) or "DH_KEY_TOO_SMALL" in repr(e):
                    with open(os.path.join(BASE_DIR, "AFIP_SSL_WARNING.txt"), "w", encoding="utf-8", errors="ignore") as f:
                        f.write(repr(e))
            except Exception:
                pass
            continue

    # fallo total
    try:
        with open(os.path.join(BASE_DIR, "AFIP_SOAP_CALL_ERROR.txt"), "w", encoding="utf-8", errors="ignore") as f:
            f.write(repr(last_exc))
    except Exception:
        pass
    raise RuntimeError(f"No se pudo llamar SOAP ({action}): {last_exc}")

def _afip_wsaa_get_token_sign(self, *, env: str, cert_path: str, key_path: str, service: str = 'wsfe') -> tuple[str, str]:
    """Genera TRA, lo firma con OpenSSL y llama WSAA loginCms (requests)."""
    url_wsaa = "https://wsaahomo.afip.gov.ar/ws/services/LoginCms" if env == "HOMOLOGACION" else "https://wsaa.afip.gov.ar/ws/services/LoginCms"
    wsaa_ns = "http://wsaa.view.sua.dvadac.desein.afip.gov"
    soap_ns = "http://schemas.xmlsoap.org/soap/envelope/"

    now = datetime.now(timezone.utc)
    gen = (now - timedelta(seconds=60)).strftime("%Y-%m-%dT%H:%M:%SZ")
    exp = (now + timedelta(hours=10)).strftime("%Y-%m-%dT%H:%M:%SZ")

    tra_xml = f'''<?xml version="1.0" encoding="UTF-8"?>
<loginTicketRequest version="1.0">
  <header>
<uniqueId>{int(now.timestamp())}</uniqueId>
<generationTime>{gen}</generationTime>
<expirationTime>{exp}</expirationTime>
  </header>
  <service>{service or 'wsfe'}</service>
</loginTicketRequest>
'''
    cache_dir = os.path.join(BASE_DIR, "AFIP_CACHE")
    os.makedirs(cache_dir, exist_ok=True)
    tra_path = os.path.join(cache_dir, "TRA.xml")
    cms_path = os.path.join(cache_dir, "TRA.cms")
    with open(tra_path, "w", encoding="utf-8") as f:
        f.write(tra_xml)

    # Firmar TRA con OpenSSL CMS (PEM)
    subprocess.check_call([
        "openssl", "cms", "-sign",
        "-signer", cert_path,
        "-inkey", key_path,
        "-in", tra_path,
        "-out", cms_path,
        "-nodetach",
        "-outform", "PEM",
    ])

    pem = Path(cms_path).read_text(encoding="utf-8", errors="ignore")
    pem = pem.replace("-----BEGIN CMS-----", "").replace("-----END CMS-----", "")
    pem = pem.replace("-----BEGIN PKCS7-----", "").replace("-----END PKCS7-----", "")
    cms_b64 = "".join(pem.split())

    body_xml = f'''<wsaa:loginCms xmlns:wsaa="{wsaa_ns}">
  <wsaa:in0>{cms_b64}</wsaa:in0>
</wsaa:loginCms>'''

    envelope = f'''<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope xmlns:soapenv="{soap_ns}" xmlns:wsaa="{wsaa_ns}">
  <soapenv:Header/>
  <soapenv:Body>
{body_xml}
  </soapenv:Body>
</soapenv:Envelope>'''

    xml = self._afip_soap_post_requests(
        url=url_wsaa,
        action="loginCms",
        envelope=envelope,
        req_file="AFIP_WSAA_LAST_REQUEST.xml",
        resp_file="AFIP_WSAA_LAST_RESPONSE.xml",
    )

    # Extraer loginCmsReturn (TA XML escapado)
    root = ET.fromstring(xml)
    ret = None
    for el in root.iter():
        if isinstance(el.tag, str) and el.tag.lower().endswith("logincmsreturn"):
            ret = el.text
            break
    if not ret:
        mm = re.search(r"<loginCmsReturn>([\s\S]*?)</loginCmsReturn>", xml)
        if mm:
            ret = mm.group(1)
    if not ret:
        raise RuntimeError("WSAA: no se encontró loginCmsReturn (ver AFIP_WSAA_LAST_RESPONSE.xml)")

    # loginCmsReturn viene con entidades HTML (&lt; &gt;), parsear
    ret = ret.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&amp;", "&")
    ta = ET.fromstring(ret)
    token = ta.findtext(".//token") or ""
    sign = ta.findtext(".//sign") or ""
    if not token or not sign:
        raise RuntimeError("WSAA: Token/Sign vacío (ver AFIP_WSAA_LAST_RESPONSE.xml)")
    return token.strip(), sign.strip()

def _afip_emitir_cae_wsfev1(self, *, tipo_cbte: str, concepto: int, pto_vta: int, doc_tipo: int, doc_nro: int, cond_iva_receptor_id=None,
                           imp_total: float, imp_neto: float, imp_iva: float, iva_pct: float, iva_detalle: list = None,
                           fch_cbte: str = None, cbtes_asoc: list = None,
                           fch_serv_desde: str = None, fch_serv_hasta: str = None, fch_vto_pago: str = None) -> dict:
    """Emite CAE por WSFEv1 con SOAP manual por requests."""
    cfg = self._afip_load_cfg()
    env = (cfg.get("env") or "PRODUCCION").upper()
    cuit_emisor = solo_digitos(str(cfg.get("cuit_emisor", "")))
    cert_path = (cfg.get("cert_path") or "").strip()
    key_path = (cfg.get("key_path") or "").strip()

    # Permitir rutas relativas (por ejemplo: "certificado.crt") guardadas en la carpeta de datos.
    cert_path_raw = cert_path
    key_path_raw = key_path
    try:
        if cert_path and (not os.path.isabs(cert_path)):
            p = os.path.join(BASE_DIR, cert_path)
            if os.path.exists(p):
                cert_path = p
            else:
                p2 = os.path.join(APP_DIR, cert_path_raw)
                if os.path.exists(p2):
                    cert_path = p2
        if key_path and (not os.path.isabs(key_path)):
            p = os.path.join(BASE_DIR, key_path)
            if os.path.exists(p):
                key_path = p
            else:
                p2 = os.path.join(APP_DIR, key_path_raw)
                if os.path.exists(p2):
                    key_path = p2
    except Exception:
        pass

    if not cuit_emisor or not cert_path or not key_path:
        raise RuntimeError("Config AFIP incompleta (cuit_emisor/cert_path/key_path)")
    if not os.path.exists(cert_path) or not os.path.exists(key_path):
        raise RuntimeError("No existe cert_path o key_path (ver afip_config.json)")

    token, sign = self._afip_wsaa_get_token_sign(env=env, cert_path=cert_path, key_path=key_path)

    wsfe_urls = ["https://wswhomo.afip.gov.ar/wsfev1/service.asmx"] if env == "HOMOLOGACION" else [
        "https://servicios1.afip.gov.ar/wsfev1/service.asmx",
        "https://servicios1.afip.gob.ar/wsfev1/service.asmx"
    ]
    # Intentar primero el endpoint oficial (.gov.ar) y si falla, usar fallback (.gob.ar).
    def _wsfe_call(*, action: str, envelope: str, req_file: str, resp_file: str):
        last_exc = None
        for _url in wsfe_urls:
            try:
                return self._afip_soap_post_requests(url=_url, action=action, envelope=envelope,
                                                  req_file=req_file, resp_file=resp_file)
            except Exception as e:
                last_exc = e
                try:
                    with open("AFIP_ENDPOINT_FAIL.txt", "a", encoding="utf-8") as _ff:
                        _msg = f"[{datetime.now().isoformat(timespec='seconds')}] WSFE URL falló: {_url}" + "\n" + f"{type(e).__name__}: {e}" + "\n\n"
                        _ff.write(_msg)
                except Exception:
                    pass
                continue
        raise last_exc

    ns_fe = "http://ar.gov.afip.dif.FEV1/"
    soap_ns = "http://schemas.xmlsoap.org/soap/envelope/"

    cbte_tipo = int(afip_cbte_tipo_num(tipo_cbte))
    pto_vta = int(pto_vta)

    # FECompUltimoAutorizado
    body_ult = f'''<FECompUltimoAutorizado xmlns="{ns_fe}">
<Auth><Token>{token}</Token><Sign>{sign}</Sign><Cuit>{cuit_emisor}</Cuit></Auth>
<PtoVta>{pto_vta}</PtoVta><CbteTipo>{cbte_tipo}</CbteTipo>
</FECompUltimoAutorizado>'''
    env_ult = f'''<?xml version="1.0" encoding="UTF-8"?>
<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soap="{soap_ns}">
<soap:Body>
{body_ult}
</soap:Body>
</soap:Envelope>'''
    xml_ult = _wsfe_call(action=f"{ns_fe}FECompUltimoAutorizado", envelope=env_ult,
                                            req_file="AFIP_LAST_REQUEST.xml", resp_file="AFIP_LAST_RESPONSE.xml")
    root = ET.fromstring(xml_ult)
    ns = {"soap": soap_ns, "fe": ns_fe}
    # AFIP responde: FECompUltimoAutorizadoResult/CbteNro
    cbte_nro_txt = root.findtext(".//fe:CbteNro", default="0", namespaces=ns) or "0"
    # a veces viene como '0.0' según parser
    ultimo = int(float(cbte_nro_txt))
    cbte_nro = ultimo + 1

    fch = (fch_cbte or datetime.now().strftime("%Y%m%d")).replace("-", "")
    imp_total = round(float(imp_total), 2)
    imp_neto = round(float(imp_neto), 2)
    imp_iva = round(float(imp_iva), 2)
    iva_pct = float(iva_pct)
    concepto = int(concepto)
    doc_tipo = int(doc_tipo)
    doc_nro = int(doc_nro)

    # Fechas de servicio / período de facturación (solo Concepto 2 o 3)
    # AFIP espera formato YYYYMMDD.
    def _ymd_or_fch(v):
        v = (v or "").strip()
        if not v:
            return fch
        v = v.replace("-", "").replace("/", "")
        if len(v) == 8 and v.isdigit():
            # si empieza con 20xx ya es YYYYMMDD
            if v.startswith("20"):
                return v
            # DDMMYYYY
            return v[4:8] + v[2:4] + v[0:2]
        return fch

    fch_serv_desde = _ymd_or_fch(fch_serv_desde)
    fch_serv_hasta = _ymd_or_fch(fch_serv_hasta)
    fch_vto_pago = _ymd_or_fch(fch_vto_pago)
    # Para Concepto 1 (Productos) NO deben informarse fechas de servicio (10049)
    fechas_serv_xml = ""
    if int(concepto) in (2, 3):
        fechas_serv_xml = (
            f"<FchServDesde>{fch_serv_desde}</FchServDesde>"
            f"<FchServHasta>{fch_serv_hasta}</FchServHasta>"
            f"<FchVtoPago>{fch_vto_pago}</FchVtoPago>"
        )


    cond_iva_xml = ""
    try:
        cid = int(cond_iva_receptor_id or 0)
    except Exception:
        cid = 0
    if cid > 0:
        cond_iva_xml = f"<CondicionIVAReceptorId>{cid}</CondicionIVAReceptorId>"

    # Comprobantes asociados (para Notas de Crédito/Débito, etc.)
    asoc_xml = ""
    if cbtes_asoc:
        try:
            parts = []
            for a in (cbtes_asoc or []):
                t = int(a.get("tipo", 0) or 0)
                pv_a = int(a.get("pto_vta", 0) or 0)
                nro_a = int(a.get("nro", 0) or 0)
                if t > 0 and pv_a > 0 and nro_a > 0:
                    parts.append(f"<CbteAsoc><Tipo>{t}</Tipo><PtoVta>{pv_a}</PtoVta><Nro>{nro_a}</Nro></CbteAsoc>")
            if parts:
                asoc_xml = "<CbtesAsoc>" + "".join(parts) + "</CbtesAsoc>"
        except Exception:
            asoc_xml = ""

    iva_xml = ""
    if iva_detalle:
        alics = []
        for d in iva_detalle:
            try:
                pct_d = float(d.get("pct", 0) or 0)
                base_d = float(d.get("base", 0) or 0)
                imp_d = float(d.get("importe", 0) or 0)
            except Exception:
                pct_d = 0.0
                base_d = 0.0
                imp_d = 0.0
            if base_d <= 0:
                continue
            alic_id = int(self._afip_iva_id(pct_d))
            alics.append(f"<AlicIva><Id>{alic_id}</Id><BaseImp>{base_d:.2f}</BaseImp><Importe>{imp_d:.2f}</Importe></AlicIva>")
        # WSFEv1 exige el objeto <Iva> cuando ImpNeto es mayor a cero,
        # incluso si la alícuota informada es 0% (Id=3, Importe=0).
        # No omitirlo para el caso de Factura B a receptor exento con IVA 0.
        if alics:
            iva_xml = "<Iva>" + "".join(alics) + "</Iva>"
    else:
        alic_id = int(self._afip_iva_id(iva_pct))
        if imp_iva > 0 or (imp_neto > 0 and abs(float(iva_pct)) < 1e-6):
            iva_xml = f"<Iva><AlicIva><Id>{alic_id}</Id><BaseImp>{imp_neto:.2f}</BaseImp><Importe>{imp_iva:.2f}</Importe></AlicIva></Iva>"

    body_cae = f'''<FECAESolicitar xmlns="{ns_fe}">
<Auth><Token>{token}</Token><Sign>{sign}</Sign><Cuit>{cuit_emisor}</Cuit></Auth>
<FeCAEReq>
  <FeCabReq><CantReg>1</CantReg><PtoVta>{pto_vta}</PtoVta><CbteTipo>{cbte_tipo}</CbteTipo></FeCabReq>
  <FeDetReq>
<FECAEDetRequest>
  <Concepto>{concepto}</Concepto>
  <DocTipo>{doc_tipo}</DocTipo>
  <DocNro>{doc_nro}</DocNro>
  <CbteDesde>{cbte_nro}</CbteDesde>
  <CbteHasta>{cbte_nro}</CbteHasta>
  <CbteFch>{fch}</CbteFch>
  <ImpTotal>{imp_total:.2f}</ImpTotal>
  <ImpTotConc>0.00</ImpTotConc>
  <ImpNeto>{imp_neto:.2f}</ImpNeto>
  <ImpOpEx>0.00</ImpOpEx>
  <ImpTrib>0.00</ImpTrib>
  <ImpIVA>{imp_iva:.2f}</ImpIVA>
  {fechas_serv_xml}
  <MonId>PES</MonId>
  <MonCotiz>1.0000</MonCotiz>
  {cond_iva_xml}
  {asoc_xml}
  {iva_xml}
</FECAEDetRequest>
  </FeDetReq>
</FeCAEReq>
</FECAESolicitar>'''
    env_cae = f'''<?xml version="1.0" encoding="UTF-8"?>
<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:soap="{soap_ns}">
<soap:Body>
{body_cae}
</soap:Body>
</soap:Envelope>'''
    xml_cae = _wsfe_call(action=f"{ns_fe}FECAESolicitar", envelope=env_cae,
                                            req_file="AFIP_LAST_REQUEST.xml", resp_file="AFIP_LAST_RESPONSE.xml")
    root2 = ET.fromstring(xml_cae)
    cae = root2.findtext(".//fe:CAE", default="", namespaces=ns) or ""
    vto = root2.findtext(".//fe:CAEFchVto", default="", namespaces=ns) or ""
    resultado = root2.findtext(".//fe:Resultado", default="", namespaces=ns) or ""
    reproceso = root2.findtext(".//fe:Reproceso", default="", namespaces=ns) or ""
    observaciones = []
    eventos = []
    # errores/obs
    errs = []
    for er in root2.findall(".//fe:Err", namespaces=ns):
        errs.append(f"{er.findtext('fe:Code', default='', namespaces=ns)}: {er.findtext('fe:Msg', default='', namespaces=ns)}")
    for ob in root2.findall(".//fe:Obs", namespaces=ns):
        code = ob.findtext('fe:Code', default='', namespaces=ns)
        msg = ob.findtext('fe:Msg', default='', namespaces=ns)
        observaciones.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
        errs.append(f"{code}: {msg}")
    for ev in root2.findall(".//fe:Evt", namespaces=ns):
        code = ev.findtext('fe:Code', default='', namespaces=ns)
        msg = ev.findtext('fe:Msg', default='', namespaces=ns)
        eventos.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
    if (not cae) and any(e.strip().startswith("10016:") for e in errs):
        # Reintentar UNA vez con el próximo número y fecha de hoy (AFIP suele rechazar si no coincide)
        try:
            xml_ult2 = _wsfe_call(
                action=f"{ns_fe}FECompUltimoAutorizado",
                envelope=env_ult,
                req_file="AFIP_LAST_ULT_REQUEST.xml",
                resp_file="AFIP_LAST_ULT_RESPONSE.xml",
            )
            r2 = ET.fromstring(xml_ult2)
            cbte_nro_txt2 = r2.findtext(".//fe:CbteNro", default="0", namespaces=ns) or "0"
            cbte_nro2 = int(float(cbte_nro_txt2)) + 1
            fch_hoy = datetime.now().strftime("%Y%m%d")
            env_cae2 = env_cae
            env_cae2 = re.sub(r"<CbteDesde>\d+</CbteDesde>", f"<CbteDesde>{cbte_nro2}</CbteDesde>", env_cae2)
            env_cae2 = re.sub(r"<CbteHasta>\d+</CbteHasta>", f"<CbteHasta>{cbte_nro2}</CbteHasta>", env_cae2)
            env_cae2 = re.sub(r"<CbteFch>\d{8}</CbteFch>", f"<CbteFch>{fch_hoy}</CbteFch>", env_cae2)
            xml_cae = _wsfe_call(
                action=f"{ns_fe}FECAESolicitar",
                envelope=env_cae2,
                req_file="AFIP_LAST_REQUEST_RETRY.xml",
                resp_file="AFIP_LAST_RESPONSE_RETRY.xml",
            )
            root3 = ET.fromstring(xml_cae)
            cae2 = root3.findtext(".//fe:CAE", default="", namespaces=ns) or ""
            vto2 = root3.findtext(".//fe:CAEFchVto", default="", namespaces=ns) or ""
            errs2 = []
            for er in root3.findall(".//fe:Err", namespaces=ns):
                errs2.append(f"{er.findtext('fe:Code', default='', namespaces=ns)}: {er.findtext('fe:Msg', default='', namespaces=ns)}")
            for ob in root3.findall(".//fe:Obs", namespaces=ns):
                errs2.append(f"{ob.findtext('fe:Code', default='', namespaces=ns)}: {ob.findtext('fe:Msg', default='', namespaces=ns)}")
            if cae2:
                resultado2 = root3.findtext(".//fe:Resultado", default="", namespaces=ns) or ""
                reproceso2 = root3.findtext(".//fe:Reproceso", default="", namespaces=ns) or ""
                observaciones2 = []
                eventos2 = []
                for ob in root3.findall(".//fe:Obs", namespaces=ns):
                    code = ob.findtext('fe:Code', default='', namespaces=ns)
                    msg = ob.findtext('fe:Msg', default='', namespaces=ns)
                    observaciones2.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
                for ev in root3.findall(".//fe:Evt", namespaces=ns):
                    code = ev.findtext('fe:Code', default='', namespaces=ns)
                    msg = ev.findtext('fe:Msg', default='', namespaces=ns)
                    eventos2.append({'codigo': str(code or '').strip(), 'mensaje': str(msg or '').strip()})
                return {"pto_vta": pto_vta, "cbte_nro": cbte_nro2, "cae": cae2, "cae_vto": vto2, "resultado": resultado2, "reproceso": reproceso2, "observaciones": observaciones2, "eventos": eventos2}
            # si sigue sin CAE, reemplazar errs para mostrar el último motivo
            errs[:] = errs2
        except Exception:
            pass

    if not cae:
        raise RuntimeError("\n".join([e for e in errs if e.strip()]) or "AFIP rechazó la solicitud (CAE vacío).")

    return {"pto_vta": pto_vta, "cbte_nro": cbte_nro, "cae": cae, "cae_vto": vto, "resultado": resultado, "reproceso": reproceso, "observaciones": observaciones, "eventos": eventos}

def _fac_v119uo2_log(text: str) -> None:
    try:
        log_dir = os.path.join(BASE_DIR, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        stamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        with open(os.path.join(log_dir, 'facturacion_emision_async_v119uo2.txt'), 'a', encoding='utf-8', errors='ignore') as f:
            f.write(f'[{stamp}] {text}\n')
    except Exception:
        pass


def _fac_log_detalle(self, cli: dict | None = None, data: dict | None = None) -> str:
    cli = cli or {}
    data = data or {}
    try:
        nombre = str(cli.get("nombre", "") or "").strip()
        cuit = str(cli.get("cuit", "") or "").strip()
    except Exception:
        nombre = ""
        cuit = ""
    try:
        tipo = str(data.get("tipo", "") or self.fac_tipo_var.get() or "").strip()
    except Exception:
        tipo = str(data.get("tipo", "") or "").strip()
    try:
        fecha = str(data.get("fecha", "") or self.fac_fecha_var.get() or "").strip()
    except Exception:
        fecha = str(data.get("fecha", "") or "").strip()
    try:
        nro = str(data.get("nro", "") or "").strip()
        pv = str(data.get("pto_vta", "") or "").strip()
        total = str(data.get("total", "") or "").strip()
    except Exception:
        nro = pv = total = ""
    partes = []
    if nombre:
        partes.append(f"Cliente={nombre}")
    if cuit:
        partes.append(f"CUIT={cuit}")
    if tipo:
        partes.append(f"Tipo={tipo}")
    if fecha:
        partes.append(f"Fecha={fecha}")
    if pv or nro:
        partes.append(f"Comprobante={pv}-{nro}".strip('-'))
    if total:
        partes.append(f"Total={total}")
    return " | ".join(partes)





def _fac_emision_async_open(self, title: str = 'Emitiendo factura…', detail: str = 'Conectando con AFIP…'):
    try:
        self._fac_emision_async_close()
    except Exception:
        pass
    try:
        if hasattr(self, 'fac_emit_btn') and self.fac_emit_btn is not None:
            try:
                self._fac_emit_btn_prev_text = str(self.fac_emit_btn.cget('text') or '')
            except Exception:
                self._fac_emit_btn_prev_text = 'Emitir CAE y guardar PDF'
            try:
                self.fac_emit_btn.configure(state='disabled', text='Emitiendo…')
            except Exception:
                pass
    except Exception:
        pass
    win = tk.Toplevel(self)
    win.title('Facturación')
    try:
        win.transient(self)
    except Exception:
        pass
    try:
        win.resizable(False, False)
    except Exception:
        pass
    try:
        win.protocol('WM_DELETE_WINDOW', lambda: None)
    except Exception:
        pass
    frm = tk.Frame(win, padx=18, pady=16)
    frm.pack(fill='both', expand=True)
    title_var = tk.StringVar(value=str(title or 'Procesando…'))
    detail_var = tk.StringVar(value=str(detail or 'Preparando comprobante…'))
    tk.Label(frm, textvariable=title_var, font=('Segoe UI Semibold', 12)).pack(anchor='w')
    tk.Label(frm, textvariable=detail_var, font=('Segoe UI', 10), justify='left', anchor='w', wraplength=420).pack(anchor='w', pady=(8, 10))
    pb = ttk.Progressbar(frm, orient='horizontal', mode='indeterminate', length=430)
    pb.pack(fill='x', expand=True)
    try:
        pb.start(12)
    except Exception:
        pass
    try:
        frm.update_idletasks()
        w = max(470, int(frm.winfo_reqwidth() or 470))
        h = max(138, int(frm.winfo_reqheight() or 138))
        x = max(0, int((win.winfo_screenwidth() - w) / 2))
        y = max(0, int((win.winfo_screenheight() - h) / 3))
        win.geometry(f'{w}x{h}+{x}+{y}')
    except Exception:
        pass
    try:
        win.grab_set()
    except Exception:
        pass
    try:
        win.deiconify()
        win.lift()
        win.focus_force()
        win.update_idletasks()
    except Exception:
        pass
    self._fac_emision_async_win = win
    self._fac_emision_async_pb = pb
    self._fac_emision_async_title_var = title_var
    self._fac_emision_async_detail_var = detail_var
    return win


def _fac_emision_async_update(self, title: str | None = None, detail: str | None = None):
    win = getattr(self, '_fac_emision_async_win', None)
    if win is None:
        return
    try:
        if title is not None:
            self._fac_emision_async_title_var.set(str(title))
        if detail is not None:
            self._fac_emision_async_detail_var.set(str(detail))
        win.update_idletasks()
    except Exception:
        pass


def _fac_emision_async_close(self):
    job = getattr(self, '_fac_emision_async_poll_job', None)
    if job:
        try:
            self.after_cancel(job)
        except Exception:
            pass
    self._fac_emision_async_poll_job = None
    try:
        pb = getattr(self, '_fac_emision_async_pb', None)
        if pb is not None:
            try:
                pb.stop()
            except Exception:
                pass
    except Exception:
        pass
    win = getattr(self, '_fac_emision_async_win', None)
    if win is not None:
        try:
            win.grab_release()
        except Exception:
            pass
        try:
            win.destroy()
        except Exception:
            pass
    self._fac_emision_async_win = None
    self._fac_emision_async_pb = None
    self._fac_emision_async_title_var = None
    self._fac_emision_async_detail_var = None
    self._fac_emision_async_ctx = None
    try:
        if hasattr(self, 'fac_emit_btn') and self.fac_emit_btn is not None:
            prev = str(getattr(self, '_fac_emit_btn_prev_text', '') or 'Emitir CAE y guardar PDF')
            try:
                self.fac_emit_btn.configure(state='normal', text=prev)
            except Exception:
                pass
    except Exception:
        pass


def _fac_poll_emitir_async(self):
    self._fac_emision_async_poll_job = None
    ctx = getattr(self, '_fac_emision_async_ctx', None) or {}
    q = ctx.get('queue')
    if q is None:
        return
    done = None
    while True:
        try:
            msg = q.get_nowait()
        except Empty:
            break
        if not isinstance(msg, dict):
            continue
        kind = str(msg.get('kind', '') or '')
        if kind == 'stage':
            self._fac_emision_async_update(msg.get('title'), msg.get('detail'))
        elif kind == 'done':
            done = msg
    if done is None:
        try:
            self._fac_emision_async_poll_job = self.after(120, self._fac_poll_emitir_async)
        except Exception:
            self._fac_emision_async_poll_job = None
        return
    self._fac_handle_emitir_async_done(done)


def _fac_handle_emitir_async_done(self, result: dict):
    ctx = getattr(self, '_fac_emision_async_ctx', None) or {}
    cli_ctx = dict(ctx.get('cli') or {})
    sel_raw = str(ctx.get('sel_raw', '') or '').strip()
    try:
        raw_actual = str(self.fac_combo.get() or '').strip() if hasattr(self, 'fac_combo') else ''
    except Exception:
        raw_actual = ''
    if raw_actual and raw_actual.upper() != 'CONSUMIDOR FINAL':
        sel_raw = raw_actual
    cli = _fac_resolve_cliente_emit_final(self, sel_raw, fallback=cli_ctx if isinstance(cli_ctx, dict) else None) if sel_raw else cli_ctx
    if not bool(result.get('ok')):
        err = result.get('error')
        tb_txt = str(result.get('traceback', '') or '')
        try:
            with open(os.path.join(BASE_DIR, 'AFIP_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                f.write(tb_txt or '')
                if err:
                    f.write('\n\nERROR: ' + str(err))
        except Exception:
            pass
        msg = f"No se pudo emitir CAE:\n\n{err}\n\nSe creó AFIP_ERROR_TRACE.txt"
        cola_habilitada = True
        try:
            cola_habilitada = _fac_sync_flag(self._fac_sync_cfg().get('cola_pendientes_activa', True), True)
        except Exception:
            cola_habilitada = True
        self._fac_emision_async_close()
        if cola_habilitada:
            try:
                guardar = messagebox.askyesno('ARCA/AFIP', msg + '\n\n¿Querés guardar este comprobante en la cola de pendientes para reintentar más tarde?')
            except Exception:
                guardar = False
            if guardar:
                try:
                    pend = self._fac_save_pending_record(
                        cli,
                        estado='PENDIENTE_AFIP',
                        sync_mode='ERROR_REINTENTABLE',
                        error_text=str(err),
                        intentos=1,
                    )
                    rec = pend.get('record') or {}
                    pdf = pend.get('pdf_path') or ''
                    detalle = [
                        'El comprobante quedó guardado en la cola de pendientes.',
                        '',
                        str(pdf),
                        '',
                        f"Estado: {rec.get('estado','') or '-'}",
                        f"PV / N° local: {str(rec.get('pto_vta','') or '-')} - {str(rec.get('nro','') or '-')}",
                        'Podés usar Reintentar selec., Reintentar cola o Reconciliar AFIP desde el historial.',
                    ]
                    messagebox.showwarning('ARCA/AFIP', '\n'.join(detalle))
                    return
                except Exception as e_pend:
                    messagebox.showerror('ARCA/AFIP', msg + f"\n\nAdemás falló el guardado en cola:\n{e_pend}")
                    return
        messagebox.showerror('ARCA/AFIP', msg)
        return

    resp = dict(result.get('resp') or {})
    pv = str(resp.get('pto_vta', ''))
    nro = str(resp.get('cbte_nro', ''))
    cae = str(resp.get('cae', ''))
    cae_vto = str(resp.get('cae_vto', ''))
    resultado_afip = str(resp.get('resultado', '') or '').strip().upper()
    estado_comp = 'AUTORIZADO' if cae else ('PENDIENTE' if resultado_afip == 'P' else 'RECHAZADO')

    self._fac_emision_async_update('Generando comprobante…', 'Armando PDF y preparando guardado final…')
    try:
        self.update_idletasks()
    except Exception:
        pass

    data = self._fac_build_data(cli, cae=cae, cae_vto=cae_vto, nro=nro, pto_vta=pv)
    data['_cliente_emitido_raw'] = str(ctx.get('sel_raw', '') or '')
    data['_cliente_emitido_snapshot'] = dict(cli or {})
    data['estado'] = estado_comp
    data['afip_resultado'] = resultado_afip
    data['afip_reproceso'] = str(resp.get('reproceso', '') or '')
    data['afip_observaciones'] = list(resp.get('observaciones') or [])
    data['afip_eventos'] = list(resp.get('eventos') or [])
    data['sync_mode'] = 'ONLINE'
    data['afip_sync_pending'] = False
    data['afip_sync_estado'] = 'SINCRONIZADO'
    data['afip_sync_error'] = ''
    data['afip_sync_intentos'] = 1
    data['afip_sync_ultimo_intento'] = _fac_now_stamp()
    data['afip_sync_historial'] = [{'fecha': _fac_now_stamp(), 'accion': 'EMISION_OK', 'detalle': f'CAE {cae}'}]
    data['afip_reconciliacion_estado'] = 'OK'
    data['afip_reconciliacion_detalle'] = 'Comprobante emitido y autorizado por AFIP.'
    data['afip_reconciliacion_fecha'] = _fac_now_stamp()
    data['contingencia_manual'] = False
    try:
        log_event('FACTURACION', 'CAE aprobado', detalle=f"{_fac_log_detalle(self, cli, data)} | CAE={cae} | Vto={cae_vto}")
    except Exception:
        pass

    try:
        with open(os.path.join(BASE_DIR, 'FAC_CLIENTE_EMISION_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
            f.write('SEL_RAW=' + str(sel_raw) + '\n')
            f.write('CLI_CTX=' + repr(cli_ctx) + '\n')
            f.write('CLI_FINAL=' + repr(cli) + '\n')
            f.write('DATA_RAW=' + repr(data.get('_cliente_emitido_raw', '')) + '\n')
            f.write('DATA_SNAPSHOT=' + repr(data.get('_cliente_emitido_snapshot', {})) + '\n')
    except Exception:
        pass
    pdf = ''
    try:
        pdf = self._fac_pdf(cli, data)
    except Exception as e_pdf:
        try:
            log_exception('FACTURACION', 'FAC_PDF_ERROR_TRACE', e_pdf, detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass
        try:
            with open(os.path.join(BASE_DIR, 'FAC_PDF_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                f.write(traceback.format_exc())
        except Exception:
            pass

        self._fac_emision_async_update('Guardando factura…', 'AFIP aprobó el CAE. Guardando comprobante sin PDF…')
        try:
            self.update_idletasks()
        except Exception:
            pass
        try:
            store_res = self._fac_store(cli, data, pdf_path='')
            self._fac_invalidate_runtime_caches(facturas=True, reportes=True)
            self._fac_sync_queue_rebuild(persist=True)
        except Exception as e_store:
            try:
                log_exception('FACTURACION', 'FAC_STORE_ERROR_TRACE', e_store, detalle=_fac_log_detalle(self, cli, data))
            except Exception:
                pass
            try:
                with open(os.path.join(BASE_DIR, 'FAC_STORE_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                    f.write(traceback.format_exc())
            except Exception:
                pass
            self._fac_load_hist()
            self._fac_emision_async_close()
            messagebox.showerror('Factura', 'AFIP aprobó la factura (CAE obtenido), pero hubo un error guardando el comprobante. Revisá FAC_STORE_ERROR_TRACE.txt en la carpeta de datos.')
            return

        try:
            log_event('FACTURACION', 'Factura guardada sin PDF', detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass
        self._fac_emision_async_close()
        messagebox.showerror('Factura', 'AFIP aprobó la factura (CAE obtenido), pero falló la generación del PDF.\nLa factura quedó guardada igual (sin PDF).\nRevisá FAC_PDF_ERROR_TRACE.txt en la carpeta de datos.')
        return

    self._fac_emision_async_update('Guardando factura…', 'Persistiendo comprobante y actualizando historial…')
    try:
        self.update_idletasks()
    except Exception:
        pass
    try:
        store_res = self._fac_store(cli, data, pdf)
        self._fac_invalidate_runtime_caches(facturas=True, reportes=True)
        self._fac_sync_queue_rebuild(persist=True)
    except Exception:
        try:
            with open(os.path.join(BASE_DIR, 'FAC_STORE_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                f.write(traceback.format_exc())
        except Exception:
            pass
        self._fac_load_hist()
        self._fac_emision_async_close()
        messagebox.showerror('Factura', 'AFIP aprobó la factura (CAE obtenido), pero hubo un error guardando el comprobante. Revisá FAC_STORE_ERROR_TRACE.txt en la carpeta de datos.')
        return

    self._fac_load_hist()
    self._fac_update_sync_ui()
    # V119UQ2: el mensaje final al usuario queda limpio.
    # La rentabilidad y los avisos técnicos se conservan internamente en store_res/logs,
    # pero ya no se muestran en este cartel de emisión exitosa.
    detalle = ['Factura emitida y guardada:', '', str(pdf), '', f"Estado: {data.get('estado','') or '-'}", f"Resultado AFIP: {data.get('afip_resultado','') or '-'}", f"CAE: {cae or '-'}", f"Vto. CAE: {cae_vto or '-'}"]
    try:
        self._fac_refresh_num_preview()
    except Exception:
        pass
    self._fac_emision_async_close()
    messagebox.showinfo('Factura', '\n'.join(detalle))


def _fac_emitir_y_guardar(self):
    cli, sel_raw = self._fac_get_selected_cliente_for_emit()
    if (not self._fact_is_cf(cli)) and (not str(cli.get('cond_iva', '') or '').strip()):
        cond_inferida = _fac_infer_cond_iva_from_tipo(self.fac_tipo_var.get() if hasattr(self, 'fac_tipo_var') else '', cli.get('cuit', ''))
        if cond_inferida:
            cli = dict(cli or {})
            cli['cond_iva'] = cond_inferida
    try:
        log_event("FACTURACION", "Inicio emisión factura", detalle=_fac_log_detalle(self, cli, {'cliente_raw': sel_raw, 'cliente_resuelto': cli.get('nombre', ''), 'cliente_cuit': cli.get('cuit', '')}))
    except Exception:
        pass
    if not self.fac_items:
        messagebox.showwarning("Factura", "Agregá al menos un item.")
        return
    pto = int(self._fac_get_pto_vta_actual() or 0)
    if not pto:
        messagebox.showwarning('Factura', 'Configurá o seleccioná un talonario / punto de venta.')
        return

    modo_cont = bool(self._fac_modo_contingencia_activo()) if hasattr(self, '_fac_modo_contingencia_activo') else False

    if sel_raw and sel_raw.upper() != 'CONSUMIDOR FINAL':
        cli_nombre = str(cli.get('nombre', '') or '').strip()
        cli_cuit = solo_digitos(cli.get('cuit', ''))
        raw_nombre = str(sel_raw.split('| CUIT:', 1)[0] or '').strip()
        raw_cuit = solo_digitos(sel_raw)
        if raw_nombre and cli_nombre.casefold() != raw_nombre.casefold():
            cli['nombre'] = raw_nombre
            cli_nombre = raw_nombre
        if raw_cuit and cli_cuit != raw_cuit:
            cli['cuit'] = raw_cuit
            cli_cuit = raw_cuit
        if not cli_nombre or cli_nombre.upper().startswith('CONSUMIDOR FINAL'):
            messagebox.showwarning('Factura', 'El cliente seleccionado no se pudo resolver correctamente.\n\nVolvé a elegir el cliente desde el combo y probá otra vez.')
            return
        if len(cli_cuit) != 11:
            messagebox.showwarning('Factura', 'El cliente seleccionado no tiene un CUIT válido de 11 dígitos.\n\nCorregí el CUIT del cliente y probá otra vez.')
            return
        doc_tipo = 80
        doc_nro = int(cli_cuit)
        try:
            self._fac_selected_cliente_snapshot = dict(cli or {})
            self._fac_selected_cliente_raw = sel_raw
        except Exception:
            pass
    else:
        cli = _fac_cliente_cf_dict()
        doc_tipo = 99
        doc_nro = 0

    iva_general = safe_float(self.fac_iva_var.get() or "0")
    total_neto, iva, total, iva_detalle = self._fac_calc_totales()

    fch = parse_fecha_ddmmyyyy(self.fac_fecha_var.get())
    fch_cbte = fch.strftime("%Y%m%d") if fch else hoy_ymd()

    concepto = int(self._fac_get_concepto_code())
    fch_serv_desde = None
    fch_serv_hasta = None
    fch_vto_pago = None
    if concepto in (2, 3):
        d_desde = parse_fecha_ddmmyyyy(self.fac_serv_desde_var.get())
        d_hasta = parse_fecha_ddmmyyyy(self.fac_serv_hasta_var.get())
        d_vto = parse_fecha_ddmmyyyy(self.fac_serv_vto_var.get())
        if not d_desde or not d_hasta or not d_vto:
            messagebox.showwarning("Factura", "Para servicios tenés que completar Período (Desde/Hasta) y Vto. pago.")
            return
        if d_desde > d_hasta:
            messagebox.showwarning("Factura", "El período 'Desde' no puede ser mayor que 'Hasta'.")
            return
        fch_serv_desde = d_desde.strftime("%Y%m%d")
        fch_serv_hasta = d_hasta.strftime("%Y%m%d")
        fch_vto_pago = d_vto.strftime("%Y%m%d")

    cbtes_asoc = None
    if self._fac_tipo_requiere_asociado(self.fac_tipo_var.get()):
        asoc_tipo_desc = (self.fac_asoc_tipo_var.get() or "").strip()
        asoc_tipo_num = int(AFIP_TIPO_CBTE_BY_DESC.get(asoc_tipo_desc, 0) or 0)
        asoc_pv = int(solo_digitos(self.fac_asoc_pv_var.get() or "0") or 0)
        asoc_nro = int(solo_digitos(self.fac_asoc_nro_var.get() or "0") or 0)
        if (not asoc_tipo_num) or asoc_pv <= 0 or asoc_nro <= 0:
            messagebox.showwarning("ARCA/AFIP", "Para emitir una Nota de Crédito/Débito tenés que completar el comprobante asociado (Tipo, PV y N°).")
            return
        cbtes_asoc = [{"tipo": asoc_tipo_num, "pto_vta": asoc_pv, "nro": asoc_nro}]

    if modo_cont:
        try:
            pend = self._fac_save_pending_record(
                cli,
                estado='CONTINGENCIA',
                sync_mode='CONTINGENCIA_MANUAL',
                error_text='Guardado en modo contingencia manual.',
                intentos=0,
            )
        except Exception as e:
            messagebox.showerror('Factura', f'No se pudo guardar el comprobante en contingencia\n\n{e}')
            return
        rec = pend.get('record') or {}
        pdf = pend.get('pdf_path') or ''
        detalle = [
            'Comprobante guardado en modo contingencia / cola.',
            '',
            str(pdf),
            '',
            f"Estado: {rec.get('estado','') or '-'}",
            f"PV / N° local: {str(rec.get('pto_vta','') or '-')} - {str(rec.get('nro','') or '-')}",
            'Pendiente de sincronización con AFIP.',
        ]
        messagebox.showinfo('Factura', '\n'.join(detalle))
        return

    payload = {
        'tipo_cbte': self.fac_tipo_var.get(),
        'concepto': concepto,
        'pto_vta': pto,
        'doc_tipo': doc_tipo,
        'doc_nro': doc_nro,
        'cond_iva_receptor_id': self._afip_cond_iva_receptor_id(cli),
        'imp_total': total,
        'imp_neto': total_neto,
        'imp_iva': iva,
        'iva_pct': iva_general,
        'iva_detalle': iva_detalle,
        'fch_cbte': fch_cbte,
        'cbtes_asoc': cbtes_asoc,
        'fch_serv_desde': fch_serv_desde,
        'fch_serv_hasta': fch_serv_hasta,
        'fch_vto_pago': fch_vto_pago,
    }

    # V119UO2: la llamada a AFIP no debe ejecutarse en el hilo principal de Tkinter.
    # Antes se hacía acá mismo y Windows marcaba la ventana como "No responde" durante 50/60s.
    # Ahora solo se bloquea el botón y se muestra una ventana modal de progreso, pero la interfaz
    # sigue respirando mientras el hilo secundario espera la respuesta de AFIP.
    if getattr(self, '_fac_emision_async_ctx', None):
        try:
            messagebox.showwarning('Factura', 'Ya hay una emisión de factura en curso. Esperá a que termine antes de emitir otra.')
        except Exception:
            pass
        return

    q = Queue()
    started_ts = time.time()
    # V119UP2: preparar el contexto, abrir la ventana y recién después publicarlo.
    # En V119UO2 se asignaba _fac_emision_async_ctx antes de abrir el modal, pero
    # _fac_emision_async_open() llama a _fac_emision_async_close() para limpiar
    # cualquier modal anterior; esa limpieza borraba el contexto recién creado.
    # Resultado: el hilo podía recibir el CAE, pero el polling no encontraba la cola
    # y la ventana quedaba eternamente en "Conectando con AFIP".
    async_ctx_v119up2 = {
        'cli': dict(cli or {}),
        'sel_raw': sel_raw,
        'queue': q,
        'started_ts': started_ts,
        'payload': dict(payload),
    }
    self._fac_emision_async_open('Emitiendo factura…', 'Conectando con AFIP y solicitando CAE…')
    self._fac_emision_async_ctx = async_ctx_v119up2
    try:
        _fac_v119uo2_log('V119UP2 contexto async publicado despues de abrir modal')
    except Exception:
        pass

    def _fac_emitir_worker_v119uo2():
        try:
            try:
                q.put({'kind': 'stage', 'title': 'Emitiendo factura…', 'detail': 'Esperando respuesta de AFIP. El programa sigue activo.'})
                _fac_v119uo2_log('AFIP worker iniciado: esperando CAE')
            except Exception:
                pass
            resp = self._afip_emitir_cae_wsfev1(**dict(payload))
            try:
                elapsed = time.time() - started_ts
            except Exception:
                elapsed = 0.0
            try:
                q.put({'kind': 'done', 'ok': True, 'resp': resp, 'elapsed': elapsed})
                _fac_v119uo2_log(f'AFIP worker OK en {elapsed:.1f}s')
            except Exception:
                pass
        except Exception as e:
            try:
                elapsed = time.time() - started_ts
            except Exception:
                elapsed = 0.0
            try:
                q.put({'kind': 'done', 'ok': False, 'error': str(e), 'traceback': traceback.format_exc(), 'elapsed': elapsed})
                _fac_v119uo2_log(f'AFIP worker ERROR en {elapsed:.1f}s: {e}')
            except Exception:
                pass

    try:
        th = threading.Thread(target=_fac_emitir_worker_v119uo2, name='FacturacionAFIPV119UO2', daemon=True)
        th.start()
        self._fac_emision_async_poll_job = self.after(120, self._fac_poll_emitir_async)
    except Exception as e:
        self._fac_emision_async_close()
        messagebox.showerror('Factura', f'No se pudo iniciar la emisión en segundo plano: \n\n{e}')
        return
    return


def _fac_pdf_asoc_line(self, data: dict) -> str:
    """Devuelve una línea HTML para mostrar el comprobante asociado en el PDF (si corresponde)."""
    try:
        tipo = str(data.get("tipo","") or "")
        if not self._fac_tipo_requiere_asociado(tipo):
            return ""
        a = data.get("asoc") or {}
        if not isinstance(a, dict):
            return ""
        pv = int(solo_digitos(str(a.get("pto_vta","0"))) or 0)
        nro = int(solo_digitos(str(a.get("nro","0"))) or 0)
        tdesc = (a.get("tipo") or "").strip()
        # si en data viene la descripción, mostrarla; si viniera número, mapearlo
        if tdesc.isdigit():
            tdesc = AFIP_TIPO_CBTE_BY_CODE.get(int(tdesc), tdesc)
        if pv and nro:
            pv_str = f"{pv:04d}"
            nro_str = f"{nro:08d}"
            return f"Comprobante asociado: <b>{tdesc}</b> {pv_str}-{nro_str}"
    except Exception:
        pass
    return ""

def _pdf_html_escape(self, value) -> str:
    import html
    s = str(value or "")
    return html.escape(s, quote=False).replace("\n", "<br/>")

def _fac_pdf_output_path(self, cli: dict, data: dict) -> str:
    cli = self._fac_resolve_cli_for_pdf(cli, data)
    try:
        raw_dbg = str(data.get('_cliente_emitido_raw', '') or '').strip()
        if raw_dbg and raw_dbg.upper() != 'CONSUMIDOR FINAL':
            cli = _fac_force_cliente_from_raw(self, raw_dbg, base=cli)
    except Exception:
        pass
    override = str(data.get("_pdf_output_path", "") or "").strip()
    if override:
        return override
    tipo = str(data.get("tipo","Factura"))
    letra = "A" if " A" in tipo else ("B" if " B" in tipo else ("M" if " M" in tipo else "C"))
    pv = int(solo_digitos(str(data.get("pto_vta","0"))) or 0)
    nro = int(solo_digitos(str(data.get("nro","0"))) or 0)
    pv_str = f"{pv:04d}" if pv else str(data.get("pto_vta",""))
    nro_str = f"{nro:08d}" if nro else str(data.get("nro",""))
    comp_str = f"{pv_str}-{nro_str}" if pv_str and nro_str else str(data.get("nro",""))

    folder = self._fact_folder_for(cli, data.get("fecha",""))
    pref = "FACTURA"
    tupper = tipo.strip().upper()
    if tupper.startswith("NOTA DE CRÉDITO") or tupper.startswith("NOTA DE CREDITO"):
        pref = "NOTA_CREDITO"
    elif tupper.startswith("NOTA DE DÉBITO") or tupper.startswith("NOTA DE DEBITO"):
        pref = "NOTA_DEBITO"
    elif tupper.startswith("RECIBO"):
        pref = "RECIBO"
    fname = f"{pref}_{letra}_{sanitize_name(cli.get('nombre','CF'))}_{comp_str}_{hoy_ymd()}.pdf".replace(" ", "_")
    try:
        with open(os.path.join(BASE_DIR, 'FAC_CLIENTE_PDF_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
            f.write('RAW=' + str(data.get('_cliente_emitido_raw', '')) + '\n')
            f.write('CLI=' + repr(cli) + '\n')
            f.write('FOLDER=' + str(folder) + '\n')
            f.write('FNAME=' + str(fname) + '\n')
    except Exception:
        pass
    return os.path.join(folder, fname)

def _fac_register_pdf_output(self, cli: dict, data: dict, output_path: str) -> None:
    if not str(output_path or '').strip():
        return
    try:
        cli = self._fac_resolve_cli_for_pdf(cli, data)
        raw_dbg = str(data.get('_cliente_emitido_raw', '') or '').strip()
        if raw_dbg and raw_dbg.upper() != 'CONSUMIDOR FINAL':
            cli = _fac_force_cliente_from_raw(self, raw_dbg, base=cli)
    except Exception:
        pass
    try:
        from gv_core_shared_files import register_generated_file
        tipo_doc = str(data.get('tipo', '') or 'FACTURA')
        entidad = 'CONSUMIDOR FINAL' if self._fact_is_cf(cli) else str(cli.get('nombre', 'Cliente') or 'Cliente')
        metadata_extra = {
            'pto_vta': str(data.get('pto_vta', '') or ''),
            'cae': str(data.get('cae', '') or ''),
            'total': float(data.get('total', 0.0) or 0.0),
            'reimpresion': bool(data.get('_es_reimpresion', False)),
            'repr_version': str(data.get('_pdf_repr_version', '') or ''),
        }
        register_generated_file(
            self,
            file_path=output_path,
            kind='pdf',
            tipo_documento=tipo_doc,
            tipo_carpeta='FACTURAS',
            coleccion_origen='facturas',
            entidad=entidad,
            entidad_tipo='cliente',
            fecha_documento=str(data.get('fecha', '') or hoy_str()),
            numero_documento=str(data.get('nro', '') or ''),
            usar_entidad=True,
            usar_fecha=True,
            metadata_extra=metadata_extra,
        )
    except Exception as exc:
        try:
            log_exception('FACTURACION', 'FAC_REGISTRO_ARCHIVO_GENERADO', exc, detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass


def _fac_pdf(self, cli: dict, data: dict) -> str:
    """Genera el PDF de factura.

    Primero intenta el formato profesional. Si aparece un problema puntual de maquetado
    o recursos, genera automáticamente una versión simplificada para no perder el PDF.
    Además registra el archivo generado y sus metadatos en PRO_14.
    """
    try:
        cli = self._fac_resolve_cli_for_pdf(cli, data)
    except Exception:
        pass
    try:
        output = self._fac_pdf_profesional(cli, data)
    except Exception as e_prof:
        try:
            log_exception("FACTURACION", "FAC_PDF_PROFESIONAL", e_prof, detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass
        try:
            with open(os.path.join(BASE_DIR, "FAC_PDF_ERROR_TRACE.txt"), "w", encoding="utf-8", errors="ignore") as f:
                f.write(traceback.format_exc())
        except Exception:
            pass
        try:
            log_event("FACTURACION", "Fallback PDF básico", detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass
        try:
            output = self._fac_pdf_basico(cli, data)
        except Exception as e_bas:
            try:
                log_exception("FACTURACION", "FAC_PDF_BASICO", e_bas, detalle=_fac_log_detalle(self, cli, data))
            except Exception:
                pass
            raise
    # En la emisión en segundo plano se difiere el registro de metadatos al hilo Tk.
    # La generación del PDF no debe llamar integraciones de la aplicación que puedan
    # consultar widgets o bloquear el bucle gráfico.
    if not bool(data.get('_fac_skip_register_pdf_output', False)):
        try:
            self._fac_register_pdf_output(cli, data, output)
        except Exception:
            pass
    return output

def _fac_pdf_profesional(self, cli: dict, data: dict) -> str:
    """Genera PDF de factura con formato profesional (estilo clásico), sin texto 'OFICIAL'."""
    cli = self._fac_resolve_cli_for_pdf(cli, data)
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.graphics.barcode.qr import QrCodeWidget
    from reportlab.graphics.shapes import Drawing
    import base64, json as _json, urllib.parse as _urlparse
    import datetime as _dt

    esc = self._pdf_html_escape

    styles = getSampleStyleSheet()
    normal = styles["Normal"]
    small = ParagraphStyle("small", parent=normal, fontSize=8.5, leading=10)
    um_style = ParagraphStyle("um_style", parent=small, fontSize=7.2, leading=8.5, wordWrap="CJK")
    code_style = ParagraphStyle("code_style", parent=small, fontSize=7.4, leading=8.6, wordWrap="CJK", splitLongWords=1)
    cell_num_style = ParagraphStyle("cell_num_style", parent=small, fontSize=7.6, leading=8.6, alignment=2, wordWrap="CJK", splitLongWords=1)
    cell_qty_style = ParagraphStyle("cell_qty_style", parent=small, fontSize=7.8, leading=8.6, alignment=2)
    bold = ParagraphStyle("bold", parent=normal, fontName="Helvetica-Bold", fontSize=9, leading=11)
    title = ParagraphStyle("title", parent=normal, fontName="Helvetica-Bold", fontSize=14, leading=16)
    big_letter = ParagraphStyle("big", parent=normal, fontName="Helvetica-Bold", fontSize=28, leading=28, alignment=1)

    tipo = str(data.get("tipo","Factura"))
    letra = "A" if " A" in tipo else ("B" if " B" in tipo else ("M" if " M" in tipo else "C"))
    cbte_tipo_num = int(afip_cbte_tipo_num(tipo))
    cod_afip = f"{int(cbte_tipo_num):02d}"

    pv = int(solo_digitos(str(data.get("pto_vta","0"))) or 0)
    nro = int(solo_digitos(str(data.get("nro","0"))) or 0)
    pv_str = f"{pv:04d}" if pv else str(data.get("pto_vta",""))
    nro_str = f"{nro:08d}" if nro else str(data.get("nro",""))
    comp_str = f"{pv_str}-{nro_str}" if pv_str and nro_str else str(data.get("nro",""))

    path = self._fac_pdf_output_path(cli, data)

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=15*mm, rightMargin=15*mm, topMargin=12*mm, bottomMargin=12*mm)
    story = []

    logo_path = ruta_recurso(LOGO_ARCHIVO)
    logo = ""
    if os.path.exists(logo_path):
        try:
            from reportlab.lib.utils import ImageReader
            ir = ImageReader(logo_path)
            iw, ih = ir.getSize()
            max_w, max_h = 55 * mm, 18 * mm
            if iw and ih:
                scale = min(float(max_w) / float(iw), float(max_h) / float(ih))
                logo = Image(logo_path, width=float(iw) * scale, height=float(ih) * scale)
            else:
                logo = Image(logo_path, width=max_w, height=max_h)
        except Exception:
            try:
                logo = Image(logo_path, width=55 * mm, height=18 * mm)
            except Exception:
                logo = ""

    emisor_snap = data.get("_emisor_snapshot") or {}
    emisor_nombre = str(emisor_snap.get("nombre", EMPRESA_NOMBRE) or EMPRESA_NOMBRE)
    emisor_lineas = list(emisor_snap.get("lineas") or EMPRESA_LINEAS)
    emisor_cuit = str(emisor_snap.get("cuit", EMPRESA_CUIT) or EMPRESA_CUIT)
    emisor_lineas = _fac_empresa_lineas_pdf(emisor_lineas, cuit=emisor_cuit, incluir_cuit=True)
    emisor_cond_iva = str(emisor_snap.get("cond_iva", "Responsable Inscripto") or "Responsable Inscripto")
    emisor_iibb = str(emisor_snap.get("ingresos_brutos", EMPRESA_INGRESOS_BRUTOS) or EMPRESA_INGRESOS_BRUTOS)
    emisor_inicio = str(emisor_snap.get("inicio_actividades", EMPRESA_INICIO_ACTIVIDADES) or EMPRESA_INICIO_ACTIVIDADES)

    emisor_lines = [f"<b>{esc(emisor_nombre)}</b>"] + [esc(x) for x in emisor_lineas] + [f"Condición IVA: {esc(emisor_cond_iva)}"]
    emisor_html = "<br/>".join(emisor_lines)

    caja_letra = Table(
        [[Paragraph(letra, big_letter)],
         [Paragraph(f"<b>CÓDIGO</b><br/>{cod_afip}", small)]],
        colWidths=[28*mm], rowHeights=[16*mm, 12*mm]
    )
    caja_letra.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
    ]))

    concepto = int(data.get("concepto", 1) or 1)
    periodo_desde = (data.get("periodo_desde","") or "").strip()
    periodo_hasta = (data.get("periodo_hasta","") or "").strip()
    vto_pago = (data.get("vto_pago","") or "").strip()
    cond_venta = (data.get("cond_venta","") or "").strip() or "Contado"

    caja_comp_rows = [
        [Paragraph(f"<b>{esc(tipo)}</b>", title)],
        [Paragraph(f"Punto de venta: <b>{pv_str}</b>", bold)],
        [Paragraph(f"Comprobante N°: <b>{nro_str}</b>", bold)],
        [Paragraph(f"Fecha: <b>{esc(data.get('fecha',''))}</b>", bold)],
    ]
    caja_comp_rows += [
        [Paragraph(f"Ingresos Brutos: <b>{esc(emisor_iibb)}</b>", small)],
        [Paragraph(f"Inicio de Actividades: <b>{esc(emisor_inicio)}</b>", small)],
    ]

    caja_comp = Table(caja_comp_rows, colWidths=[55*mm])
    caja_comp.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
        ("LEFTPADDING",(0,0),(-1,-1),6),
        ("RIGHTPADDING",(0,0),(-1,-1),6),
        ("TOPPADDING",(0,0),(-1,-1),4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))

    header = Table([[logo, Paragraph(emisor_html, small), caja_letra, caja_comp]], colWidths=[60*mm, 65*mm, 28*mm, 55*mm])
    header.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),0),("RIGHTPADDING",(0,0),(-1,-1),0)]))
    story.append(header)
    story.append(Spacer(1, 6))

    doc_receptor_lbl = "CUIT" if solo_digitos(cli.get("cuit", "")) else "Documento"
    doc_receptor_val = cli.get("cuit", "") or "Consumidor Final"
    receptor_tbl = Table([
        ["Señor/es:", Paragraph(esc(cli.get("nombre","")), small)],
        [f"{doc_receptor_lbl}:", Paragraph(esc(doc_receptor_val), small)],
        ["Domicilio:", Paragraph(esc(cli.get("direccion","")), small)],
        ["Localidad/Prov.:", Paragraph(esc(f"{cli.get('localidad','')} - {cli.get('provincia','')}"), small)],
        ["Condición IVA:", Paragraph(esc(cli.get("cond_iva","")), small)],
    ], colWidths=[30*mm, 150*mm])
    receptor_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("GRID",(0,0),(-1,-1),0.25,colors.lightgrey),
        ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
        ("FONTSIZE",(0,0),(-1,-1),9),
        ("LEFTPADDING",(0,0),(-1,-1),6),
        ("RIGHTPADDING",(0,0),(-1,-1),6),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]))
    story.append(receptor_tbl)
    story.append(Spacer(1, 4))

    cond_html = f"Condición de venta: <b>{esc(cond_venta)}</b>"
    cond_tbl = Table([[Paragraph(cond_html, small)]], colWidths=[186*mm])
    cond_tbl.setStyle(TableStyle([
        ('BOX',(0,0),(-1,-1),1,colors.black),
        ('BACKGROUND',(0,0),(-1,-1),colors.whitesmoke),
        ('LEFTPADDING',(0,0),(-1,-1),6),
        ('RIGHTPADDING',(0,0),(-1,-1),6),
        ('TOPPADDING',(0,0),(-1,-1),4),
        ('BOTTOMPADDING',(0,0),(-1,-1),4),
    ]))
    story.append(cond_tbl)
    story.append(Spacer(1, 4))
    if concepto in (2, 3) and (periodo_desde or periodo_hasta or vto_pago):
        peri_parts = []
        if periodo_desde and periodo_hasta:
            peri_parts.append(f"Período de facturación: <b>{esc(periodo_desde)}</b> al <b>{esc(periodo_hasta)}</b>")
        elif periodo_desde and not periodo_hasta:
            peri_parts.append(f"Período de facturación desde: <b>{esc(periodo_desde)}</b>")
        elif periodo_hasta and not periodo_desde:
            peri_parts.append(f"Período de facturación hasta: <b>{esc(periodo_hasta)}</b>")
        else:
            peri_parts.append("Período de facturación: <b>-</b>")
        if vto_pago:
            peri_parts.append(f"Vto. pago: <b>{esc(vto_pago)}</b>")
        peri_html = " &nbsp;&nbsp;|&nbsp;&nbsp; ".join(peri_parts)

        peri_tbl = Table([[Paragraph(peri_html, small)]], colWidths=[186*mm])
        peri_tbl.setStyle(TableStyle([
            ("BOX",(0,0),(-1,-1),1,colors.black),
            ("BACKGROUND",(0,0),(-1,-1),colors.whitesmoke),
            ("LEFTPADDING",(0,0),(-1,-1),6),
            ("RIGHTPADDING",(0,0),(-1,-1),6),
            ("TOPPADDING",(0,0),(-1,-1),4),
            ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ]))
        story.append(peri_tbl)
        story.append(Spacer(1, 6))
    else:
        story.append(Spacer(1, 6))

    asoc_html = self._fac_pdf_asoc_line(data)
    if asoc_html:
        asoc_tbl = Table([[Paragraph(asoc_html, small)]], colWidths=[186*mm])
        asoc_tbl.setStyle(TableStyle([
            ("BOX",(0,0),(-1,-1),1,colors.black),
            ("BACKGROUND",(0,0),(-1,-1),colors.whitesmoke),
            ("LEFTPADDING",(0,0),(-1,-1),6),
            ("RIGHTPADDING",(0,0),(-1,-1),6),
            ("TOPPADDING",(0,0),(-1,-1),4),
            ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ]))
        story.append(asoc_tbl)
        story.append(Spacer(1, 4))

    moneda = str(data.get("moneda", "PES") or "PES")
    cotiz = float(data.get("cotizacion_moneda", 1) or 1)
    repr_lbl = "REIMPRESIÓN" if bool(data.get("_es_reimpresion")) else "ORIGINAL"
    fiscal_tbl = Table([[Paragraph(f"Moneda: <b>{esc(moneda)}</b> &nbsp;&nbsp;|&nbsp;&nbsp; Cotización: <b>{cotiz:g}</b> &nbsp;&nbsp;|&nbsp;&nbsp; Representación: <b>{esc(repr_lbl)}</b>", small)]], colWidths=[186*mm])
    fiscal_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("BACKGROUND",(0,0),(-1,-1),colors.whitesmoke),
        ("LEFTPADDING",(0,0),(-1,-1),6),
        ("RIGHTPADDING",(0,0),(-1,-1),6),
        ("TOPPADDING",(0,0),(-1,-1),4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))
    story.append(fiscal_tbl)
    story.append(Spacer(1, 6))

    iva_def = float(data.get("iva_pct", 0) or 0)
    tdata = [["Código", "Descripción", "U.Med", "Cant.", "P.Unit", "IVA%", "Total c/IVA"]]
    for it in data.get("items", []):
        try:
            qty = float(it.get("qty", 0) or 0)
            unit = float(it.get("unit", 0) or 0)
        except Exception:
            qty = 0.0
            unit = 0.0
        base = qty * unit
        pct = it.get("iva_pct", None)
        if pct is None or pct == "":
            pct = iva_def
        try:
            pct = float(pct)
        except Exception:
            pct = iva_def
        total_it = base + (base * (pct / 100.0))

        um_cod = str(it.get("um", "") or "")
        um_desc = str(it.get("um_desc", "") or "")
        if (not um_desc) and um_cod:
            um_desc = AFIP_UNIDADES_MEDIDA_BY_CODE.get(um_cod, "")
        um_lbl = (um_desc or "")
        codigo_txt = esc(str(it.get("codigo", "") or "").strip())
        desc_txt = esc(it.get("desc", ""))
        unit_txt = fmt_money_es(unit)
        pct_txt = f"{pct:g}"
        total_txt = fmt_money_es(total_it)
        tdata.append([
            Paragraph(codigo_txt, code_style),
            Paragraph(desc_txt, small),
            Paragraph(esc(um_lbl), um_style),
            Paragraph(f"{qty:.2f}", cell_qty_style),
            Paragraph(unit_txt, cell_num_style),
            Paragraph(pct_txt, cell_num_style),
            Paragraph(total_txt, cell_num_style),
        ])

    tbl = Table(tdata, colWidths=[24*mm, 70*mm, 14*mm, 12*mm, 22*mm, 12*mm, 32*mm], repeatRows=1, splitByRow=1)
    style = [
        ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("FONTSIZE",(0,0),(-1,0),8),
        ("LEADING",(0,0),(-1,0),9),
        ("GRID",(0,0),(-1,-1),0.4,colors.grey),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("ALIGN",(3,1),(-1,-1),"RIGHT"),
        ("LEFTPADDING",(0,0),(-1,-1),4),
        ("RIGHTPADDING",(0,0),(-1,-1),4),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]
    for r in range(1, len(tdata)):
        if r % 2 == 0:
            style.append(("BACKGROUND",(0,r),(-1,r),colors.HexColor("#F7F7F7")))
    tbl.setStyle(TableStyle(style))
    story.append(tbl)
    story.append(Spacer(1, 8))

    tot_rows = [["Neto gravado", f"$ {fmt_money_es(data.get('neto', 0.0))}"]]
    iva_det = data.get("iva_detalle") or []
    if len(iva_det) <= 1:
        tot_rows.append([f"IVA {data.get('iva_pct', 0):g}%", f"$ {fmt_money_es(data.get('iva', 0.0))}"])
    else:
        for d in iva_det:
            try:
                pct = float(d.get("pct", 0) or 0)
                imp = float(d.get("importe", 0) or 0)
            except Exception:
                pct = 0.0
                imp = 0.0
            if abs(imp) < 1e-9 and abs(pct) < 1e-9:
                continue
            tot_rows.append([f"IVA {pct:g}%", f"$ {fmt_money_es(imp)}"])
    total_row_index = len(tot_rows)
    tot_rows.append(["TOTAL", f"$ {fmt_money_es(data.get('total', 0.0))}"])

    tot_tbl = Table(tot_rows, colWidths=[40*mm, 30*mm])
    tot_tbl.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("GRID",(0,0),(-1,-1),0.25,colors.lightgrey),
        ("BACKGROUND",(0,total_row_index),(-1,total_row_index),colors.whitesmoke),
        ("FONTNAME",(0,total_row_index),(-1,total_row_index),"Helvetica-Bold"),
        ("ALIGN",(1,0),(1,-1),"RIGHT"),
        ("LEFTPADDING",(0,0),(-1,-1),6),
        ("RIGHTPADDING",(0,0),(-1,-1),6),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]))

    cae = str(data.get("cae","") or "")
    cae_vto = str(data.get("cae_vto","") or "")

    qr_draw = ""
    if cae and pv and nro:
        try:
            try:
                fecha_iso = _dt.datetime.strptime(data.get("fecha",""), "%d/%m/%Y").strftime("%Y-%m-%d")
            except Exception:
                fecha_iso = _dt.datetime.now().strftime("%Y-%m-%d")
            cuit_em = int(solo_digitos(emisor_cuit))
            ccli = solo_digitos(cli.get("cuit",""))
            tipoDocRec = 99; nroDocRec = 0
            if len(ccli) == 11:
                tipoDocRec = 80; nroDocRec = int(ccli)
            data_qr = {
                "ver":1,"fecha":fecha_iso,"cuit":cuit_em,"ptoVta":pv,"tipoCmp":cbte_tipo_num,"nroCmp":nro,
                "importe":float(data.get("total",0.0)),"moneda":"PES","ctz":1,
                "tipoDocRec":tipoDocRec,"nroDocRec":nroDocRec,
                "tipoCodAut":"E","codAut":cae
            }
            payload = base64.b64encode(_json.dumps(data_qr, separators=(",",":"), ensure_ascii=False).encode("utf-8")).decode("utf-8")
            qr_url = "https://www.afip.gob.ar/fe/qr/?p=" + _urlparse.quote(payload, safe="")
            qr = QrCodeWidget(qr_url)
            x0,y0,x1,y1 = qr.getBounds()
            size = 120
            s = float(size)/float(max((x1-x0) or 1, (y1-y0) or 1))
            qr_draw = Drawing(size, size, transform=[s,0,0,s,-x0*s,-y0*s])
            qr_draw.add(qr)
        except Exception:
            qr_draw = ""

    cae_title = "Comprobante Autorizado" if cae else "Comprobante sin CAE"

    cae_panel = Table([
        [Paragraph(f"<b>{esc(cae_title)}</b>", bold)],
        [Paragraph(f"<b>CAE:</b> {esc(cae or '-')}", small)],
        [Paragraph(f"<b>Vto CAE:</b> {esc(cae_vto or '-')}", small)],
        [Paragraph(f"<b>CUIT emisor:</b> {esc(emisor_cuit)}", small)],
        [Paragraph(f"<b>PV:</b> {esc(pv_str)} &nbsp;&nbsp; <b>Comprobante:</b> {esc(comp_str)}", small)],
    ], colWidths=[55*mm])
    cae_panel.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("GRID",(0,0),(-1,-1),0.25,colors.lightgrey),
        ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
        ("LEFTPADDING",(0,0),(-1,-1),6),
        ("RIGHTPADDING",(0,0),(-1,-1),6),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]))

    if qr_draw:
        qr_panel = Table([
            [qr_draw],
            [Paragraph("<b>QR AFIP</b>", small)],
        ], colWidths=[55*mm])
    else:
        qr_panel = Table([
            [Paragraph("<b>Sin QR</b>", small)],
        ], colWidths=[55*mm])

    qr_panel.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("ALIGN",(0,0),(-1,-1),"CENTER"),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("TOPPADDING",(0,0),(-1,-1),4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
    ]))

    # Intercambiar posiciones: QR a la izquierda y totales a la derecha.
    bottom = Table([[qr_panel, cae_panel, tot_tbl]], colWidths=[55*mm, 55*mm, 70*mm])
    bottom.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP")]))
    story.append(bottom)

    story.append(Spacer(1, 6))
    for ley in self._fac_leyendas_fiscales(cli, data):
        story.append(Paragraph(esc(ley), small))
        story.append(Spacer(1, 2))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Firma y aclaración: ________________________________", normal))

    doc.build(story)
    return path

def _fac_pdf_basico(self, cli: dict, data: dict) -> str:
    """Fallback simple para no perder el PDF si falla el formato profesional."""
    cli = self._fac_resolve_cli_for_pdf(cli, data)
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm

    path = self._fac_pdf_output_path(cli, data)
    c = canvas.Canvas(path, pagesize=A4)
    width, height = A4
    margen_x = 15 * mm
    y = height - 15 * mm

    def linea(txt="", salto=5.5*mm, fuente="Helvetica", tam=9):
        nonlocal y
        if y < 18 * mm:
            c.showPage()
            y = height - 15 * mm
        c.setFont(fuente, tam)
        c.drawString(margen_x, y, str(txt or ""))
        y -= salto

    def bloque(etiqueta, valor, ancho=115):
        nonlocal y
        valor = str(valor or "")
        pref = f"{etiqueta}: " if etiqueta else ""
        palabras = (pref + valor).replace("\r", "").split()
        actual = ""
        for p in palabras:
            test = (actual + " " + p).strip()
            if len(test) > ancho and actual:
                linea(actual)
                actual = p
            else:
                actual = test
        linea(actual or pref)

    emisor_snap = data.get("_emisor_snapshot") or {}
    emisor_nombre = str(emisor_snap.get("nombre", EMPRESA_NOMBRE) or EMPRESA_NOMBRE)
    emisor_lineas = list(emisor_snap.get("lineas") or EMPRESA_LINEAS)
    emisor_cuit = str(emisor_snap.get("cuit", EMPRESA_CUIT) or EMPRESA_CUIT)
    emisor_lineas = _fac_empresa_lineas_pdf(emisor_lineas, cuit=emisor_cuit, incluir_cuit=True)
    emisor_cond_iva = str(emisor_snap.get("cond_iva", "Responsable Inscripto") or "Responsable Inscripto")
    tipo = str(data.get("tipo", "Factura") or "Factura")
    pv = int(solo_digitos(str(data.get("pto_vta","0"))) or 0)
    nro = int(solo_digitos(str(data.get("nro","0"))) or 0)
    pv_str = f"{pv:04d}" if pv else str(data.get("pto_vta",""))
    nro_str = f"{nro:08d}" if nro else str(data.get("nro",""))

    c.setTitle(f"{tipo} {pv_str}-{nro_str}")
    linea(emisor_nombre, salto=7*mm, fuente="Helvetica-Bold", tam=14)
    for ln in emisor_lineas:
        bloque("", ln)
    linea(f"Condición IVA: {emisor_cond_iva}")
    y -= 2 * mm
    c.line(margen_x, y, width - margen_x, y)
    y -= 6 * mm

    linea(tipo, salto=7*mm, fuente="Helvetica-Bold", tam=12)
    linea(f"Punto de venta: {pv_str}    Comprobante: {nro_str}", fuente="Helvetica-Bold")
    linea(f"Fecha: {data.get('fecha','')}")
    if data.get("cae"):
        linea(f"CAE: {data.get('cae','')}")
        linea(f"Vto. CAE: {data.get('cae_vto','')}")
    y -= 2 * mm

    linea("DATOS DEL CLIENTE", salto=6*mm, fuente="Helvetica-Bold", tam=11)
    bloque("Cliente", cli.get("nombre", ""))
    bloque("CUIT", cli.get("cuit", ""))
    bloque("Domicilio", cli.get("direccion", ""))
    bloque("Localidad/Prov.", f"{cli.get('localidad','')} - {cli.get('provincia','')}")
    bloque("Condición IVA", cli.get("cond_iva", ""))
    bloque("Condición de venta", data.get("cond_venta", "Contado"))
    asoc_line = re.sub(r"<[^>]+>", "", self._fac_pdf_asoc_line(data)).strip()
    if asoc_line:
        bloque("Asociado", asoc_line)
    bloque("Moneda", f"{data.get('moneda', 'PES')} | Cotización {float(data.get('cotizacion_moneda', 1) or 1):g}")
    if bool(data.get("_es_reimpresion")):
        linea(f"REIMPRESIÓN N° {int(data.get('_reimpresion_num', 1) or 1)}", fuente="Helvetica-Bold")

    concepto = int(data.get("concepto", 1) or 1)
    if concepto in (2, 3):
        if data.get("periodo_desde") or data.get("periodo_hasta"):
            bloque("Período", f"{data.get('periodo_desde','')} al {data.get('periodo_hasta','')}")
        if data.get("vto_pago"):
            bloque("Vto. pago", data.get("vto_pago", ""))

    y -= 2 * mm
    c.line(margen_x, y, width - margen_x, y)
    y -= 6 * mm

    linea("DETALLE", salto=6*mm, fuente="Helvetica-Bold", tam=11)
    iva_def = float(data.get("iva_pct", 0) or 0)
    for idx, it in enumerate(data.get("items", []), start=1):
        try:
            qty = float(it.get("qty", 0) or 0)
            unit = float(it.get("unit", 0) or 0)
        except Exception:
            qty = 0.0
            unit = 0.0
        pct = it.get("iva_pct", iva_def)
        try:
            pct = float(pct if pct not in (None, "") else iva_def)
        except Exception:
            pct = iva_def
        total_it = qty * unit * (1.0 + pct / 100.0)
        desc = str(it.get("desc", "") or "")
        cod = str(it.get("codigo", "") or "")
        um_cod = str(it.get("um", "") or "")
        um_desc = str(it.get("um_desc", "") or "") or AFIP_UNIDADES_MEDIDA_BY_CODE.get(um_cod, "")
        linea(f"Ítem {idx}", fuente="Helvetica-Bold")
        if cod:
            linea(f"Código: {cod}")
        bloque("Descripción", desc)
        linea(f"Cantidad: {qty:.2f}    U.Med: {um_desc}")
        linea(f"P.Unit: {fmt_money_es(unit)}    IVA: {pct:g}%    Total: {fmt_money_es(total_it)}")
        y -= 1 * mm

    y -= 2 * mm
    c.line(margen_x, y, width - margen_x, y)
    y -= 6 * mm

    linea("TOTALES", salto=6*mm, fuente="Helvetica-Bold", tam=11)
    linea(f"Neto gravado: $ {fmt_money_es(data.get('neto', 0.0))}")
    iva_det = data.get("iva_detalle") or []
    if len(iva_det) <= 1:
        linea(f"IVA {data.get('iva_pct', 0):g}%: $ {fmt_money_es(data.get('iva', 0.0))}")
    else:
        for d in iva_det:
            try:
                pct = float(d.get("pct", 0) or 0)
                imp = float(d.get("importe", 0) or 0)
            except Exception:
                pct = 0.0
                imp = 0.0
            if abs(imp) < 1e-9 and abs(pct) < 1e-9:
                continue
            linea(f"IVA {pct:g}%: $ {fmt_money_es(imp)}")
    linea(f"TOTAL: $ {fmt_money_es(data.get('total', 0.0))}", salto=7*mm, fuente="Helvetica-Bold", tam=12)

    y -= 2 * mm
    for ley in self._fac_leyendas_fiscales(cli, data):
        linea(ley, fuente="Helvetica-Oblique", tam=8)
    linea("PDF generado en modo simplificado por compatibilidad.", fuente="Helvetica-Oblique", tam=8)
    c.save()
    return path

def _fac_poll_finalize_factura_async_v27(self):
    """Recibe el resultado de PDF/guardado sin bloquear el bucle de Tk."""
    self._fac_finalize_factura_poll_job_v27 = None
    q = getattr(self, '_fac_finalize_factura_queue_v27', None)
    if q is None:
        return
    done = None
    while True:
        try:
            msg = q.get_nowait()
        except Empty:
            break
        if not isinstance(msg, dict):
            continue
        if msg.get('kind') == 'stage':
            self._fac_emision_async_update(msg.get('title'), msg.get('detail'))
        elif msg.get('kind') == 'done':
            done = msg
    if done is None:
        try:
            self._fac_finalize_factura_poll_job_v27 = self.after(120, self._fac_poll_finalize_factura_async_v27)
        except Exception:
            self._fac_finalize_factura_poll_job_v27 = None
        return

    self._fac_finalize_factura_queue_v27 = None
    self._fac_finalize_factura_poll_job_v27 = None
    cli = dict(done.get('cli') or {})
    data = dict(done.get('data') or {})
    pdf = str(done.get('pdf') or '')
    if not done.get('store_ok'):
        try:
            with open(os.path.join(BASE_DIR, 'FAC_STORE_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                f.write(str(done.get('store_traceback') or done.get('store_error') or 'Error desconocido al guardar factura.'))
        except Exception:
            pass
        try:
            self._fac_load_hist()
        except Exception:
            pass
        self._fac_emision_async_close()
        messagebox.showerror('Factura', 'AFIP aprobó la factura (CAE obtenido), pero hubo un error guardando el comprobante. Revisá FAC_STORE_ERROR_TRACE.txt en la carpeta de datos.')
        return

    # El registro del archivo generado se ejecuta en el hilo principal, una vez terminado
    # el PDF. La bandera interna no forma parte de los datos persistidos de la factura.
    try:
        data.pop('_fac_skip_register_pdf_output', None)
        if pdf:
            self._fac_register_pdf_output(cli, data, pdf)
    except Exception:
        pass
    try:
        self._fac_invalidate_runtime_caches(facturas=True, productos=True, reportes=True)
    except Exception:
        pass
    if done.get('pdf_error'):
        try:
            log_event('FACTURACION', 'Factura guardada sin PDF', detalle=_fac_log_detalle(self, cli, data))
        except Exception:
            pass
        # Avisar antes de ejecutar refrescos secundarios: los callbacks de Tk
        # no deben retrasar la notificación de que la factura ya quedó guardada.
        self._fac_emision_async_close()
        messagebox.showerror('Factura', 'AFIP aprobó la factura (CAE obtenido), pero falló la generación del PDF.\nLa factura quedó guardada igual (sin PDF).\nRevisá FAC_PDF_ERROR_TRACE.txt en la carpeta de datos.')
        self.after(180, self._fac_post_finalize_refresh_v30, 0)
        return

    cae = str(data.get('cae', '') or '')
    cae_vto = str(data.get('cae_vto', '') or '')
    detalle = ['Factura emitida y guardada:', '', pdf, '', f"Estado: {data.get('estado','') or '-'}", f"Resultado AFIP: {data.get('afip_resultado','') or '-'}", f"CAE: {cae or '-'}", f"Vto. CAE: {cae_vto or '-'}"]
    # Primero se informa el resultado confirmado. Los refrescos de otros módulos
    # se escalonan después para que no se ejecuten dentro del diálogo modal y
    # no retrasen la aparición del aviso de éxito.
    self._fac_emision_async_close()
    messagebox.showinfo('Factura', '\n'.join(detalle))
    self.after(180, self._fac_post_finalize_refresh_v30, 0)


def _fac_post_finalize_refresh_v30(self, index: int = 0):
    """Refresca vistas posteriores a la factura de forma escalonada en Tk."""
    callbacks = (
        '_fac_load_hist',
        '_productos_refrescar',
        '_rem_refrescar_lista',
        '_res_refresh_all',
        '_rec_docs_refrescar',
        '_fac_update_sync_ui',
        '_fac_refresh_num_preview',
    )
    try:
        idx = int(index or 0)
    except Exception:
        idx = 0
    if idx >= len(callbacks):
        return
    try:
        callback = getattr(self, callbacks[idx], None)
        if callable(callback):
            callback()
    except Exception:
        pass
    try:
        self.after(180, self._fac_post_finalize_refresh_v30, idx + 1)
    except Exception:
        pass


def _fac_handle_emitir_async_done_v27(self, result: dict):
    """Finaliza PDF y persistencia fuera del hilo gráfico; AFIP sigue su flujo previo."""
    if not bool(result.get('ok')):
        # Conserva el manejo probado de errores AFIP y de la cola de pendientes.
        return _fac_handle_emitir_async_done(self, result)

    ctx = getattr(self, '_fac_emision_async_ctx', None) or {}
    cli_ctx = dict(ctx.get('cli') or {})
    sel_raw = str(ctx.get('sel_raw', '') or '').strip()
    try:
        raw_actual = str(self.fac_combo.get() or '').strip() if hasattr(self, 'fac_combo') else ''
    except Exception:
        raw_actual = ''
    if raw_actual and raw_actual.upper() != 'CONSUMIDOR FINAL':
        sel_raw = raw_actual
    cli = _fac_resolve_cliente_emit_final(self, sel_raw, fallback=cli_ctx if isinstance(cli_ctx, dict) else None) if sel_raw else cli_ctx
    resp = dict(result.get('resp') or {})
    pv = str(resp.get('pto_vta', ''))
    nro = str(resp.get('cbte_nro', ''))
    cae = str(resp.get('cae', ''))
    cae_vto = str(resp.get('cae_vto', ''))
    resultado_afip = str(resp.get('resultado', '') or '').strip().upper()
    estado_comp = 'AUTORIZADO' if cae else ('PENDIENTE' if resultado_afip == 'P' else 'RECHAZADO')
    data = self._fac_build_data(cli, cae=cae, cae_vto=cae_vto, nro=nro, pto_vta=pv)
    data['_cliente_emitido_raw'] = str(ctx.get('sel_raw', '') or '')
    data['_cliente_emitido_snapshot'] = dict(cli or {})
    data['estado'] = estado_comp
    data['afip_resultado'] = resultado_afip
    data['afip_reproceso'] = str(resp.get('reproceso', '') or '')
    data['afip_observaciones'] = list(resp.get('observaciones') or [])
    data['afip_eventos'] = list(resp.get('eventos') or [])
    data['sync_mode'] = 'ONLINE'
    data['afip_sync_pending'] = False
    data['afip_sync_estado'] = 'SINCRONIZADO'
    data['afip_sync_error'] = ''
    data['afip_sync_intentos'] = 1
    data['afip_sync_ultimo_intento'] = _fac_now_stamp()
    data['afip_sync_historial'] = [{'fecha': _fac_now_stamp(), 'accion': 'EMISION_OK', 'detalle': f'CAE {cae}'}]
    data['afip_reconciliacion_estado'] = 'OK'
    data['afip_reconciliacion_detalle'] = 'Comprobante emitido y autorizado por AFIP.'
    data['afip_reconciliacion_fecha'] = _fac_now_stamp()
    data['contingencia_manual'] = False
    try:
        log_event('FACTURACION', 'CAE aprobado', detalle=f"{_fac_log_detalle(self, cli, data)} | CAE={cae} | Vto={cae_vto}")
    except Exception:
        pass
    try:
        with open(os.path.join(BASE_DIR, 'FAC_CLIENTE_EMISION_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
            f.write('SEL_RAW=' + str(sel_raw) + '\n')
            f.write('CLI_CTX=' + repr(cli_ctx) + '\n')
            f.write('CLI_FINAL=' + repr(cli) + '\n')
            f.write('DATA_RAW=' + repr(data.get('_cliente_emitido_raw', '')) + '\n')
            f.write('DATA_SNAPSHOT=' + repr(data.get('_cliente_emitido_snapshot', {})) + '\n')
    except Exception:
        pass

    # Resolver carpeta/ruta en el hilo principal. El worker recibe una ruta ya preparada
    # y se limita a construir el PDF y persistir datos, sin resolver carpetas compartidas
    # ni registrar metadatos a través de la instancia gráfica.
    try:
        data['_pdf_output_path'] = self._fac_pdf_output_path(cli, data)
        data['_fac_skip_register_pdf_output'] = True
    except Exception as exc_path:
        self._fac_emision_async_close()
        messagebox.showerror('Factura', f'No se pudo preparar la ruta del comprobante:\n\n{exc_path}')
        return

    q = Queue()
    self._fac_finalize_factura_queue_v27 = q
    self._fac_emision_async_update('Guardando factura…', 'Generando el PDF y guardando el comprobante en segundo plano. El programa seguirá respondiendo…')
    try:
        self.update_idletasks()
    except Exception:
        pass

    def _worker_finalize_v27():
        pdf = ''
        pdf_error = ''
        store_ok = False
        store_error = ''
        store_traceback = ''
        try:
            q.put({'kind': 'stage', 'title': 'Generando comprobante…', 'detail': 'Creando el PDF de la factura…'})
            try:
                pdf = self._fac_pdf(cli, data)
            except Exception as exc_pdf:
                pdf_error = str(exc_pdf)
                try:
                    with open(os.path.join(BASE_DIR, 'FAC_PDF_ERROR_TRACE.txt'), 'w', encoding='utf-8', errors='ignore') as f:
                        f.write(traceback.format_exc())
                except Exception:
                    pass
                try:
                    log_exception('FACTURACION', 'FAC_PDF_ERROR_TRACE', exc_pdf, detalle=_fac_log_detalle(self, cli, data))
                except Exception:
                    pass
                pdf = ''
            q.put({'kind': 'stage', 'title': 'Guardando factura…', 'detail': 'Persistiendo comprobante y registrando los movimientos relacionados…'})
            # Ambas banderas son técnicas y no forman parte de la factura persistida.
            data.pop('_fac_skip_register_pdf_output', None)
            data['_defer_ui_refresh'] = True
            try:
                self._fac_store(cli, data, pdf_path=pdf)
                store_ok = True
            except Exception as exc_store:
                store_error = str(exc_store)
                store_traceback = traceback.format_exc()
            data.pop('_defer_ui_refresh', None)
            if store_ok:
                try:
                    self._fac_sync_queue_rebuild(persist=True)
                except Exception:
                    # La factura ya fue guardada; el refresco de cola no debe revertirla.
                    pass
            q.put({'kind': 'done', 'cli': dict(cli or {}), 'data': dict(data or {}), 'pdf': pdf,
                   'pdf_error': pdf_error, 'store_ok': store_ok, 'store_error': store_error,
                   'store_traceback': store_traceback})
        except Exception as exc:
            q.put({'kind': 'done', 'cli': dict(cli or {}), 'data': dict(data or {}), 'pdf': pdf,
                   'pdf_error': pdf_error, 'store_ok': False, 'store_error': str(exc),
                   'store_traceback': traceback.format_exc()})

    try:
        threading.Thread(target=_worker_finalize_v27, name='FacturacionGuardarV27', daemon=True).start()
        self._fac_finalize_factura_poll_job_v27 = self.after(120, self._fac_poll_finalize_factura_async_v27)
    except Exception as exc:
        self._fac_finalize_factura_queue_v27 = None
        self._fac_emision_async_close()
        messagebox.showerror('Factura', f'No se pudo iniciar el guardado en segundo plano:\n\n{exc}')


def bind_facturacion_methods(cls):
    cls._afip_iva_id = _afip_iva_id
    cls._afip_cond_iva_receptor_id = _afip_cond_iva_receptor_id
    cls._save_facturas = _save_facturas
    cls._fact_next_num = _fact_next_num
    cls._fact_is_cf = _fact_is_cf
    cls._fact_cliente_storage_key = _fact_cliente_storage_key
    cls._fac_rows_for_cliente = _fac_rows_for_cliente
    cls._fac_iter_all_records = _fac_iter_all_records
    cls._fac_talonarios_cfg = _fac_talonarios_cfg
    cls._fac_talonarios_para_tipo = _fac_talonarios_para_tipo
    cls._fac_get_talonario_actual = _fac_get_talonario_actual
    cls._fac_get_pto_vta_actual = _fac_get_pto_vta_actual
    cls._fac_next_local_nro = _fac_next_local_nro
    cls._fac_refresh_num_preview = _fac_refresh_num_preview
    cls._fac_refresh_talonarios = _fac_refresh_talonarios
    cls._fac_sync_cfg = _fac_sync_cfg
    cls._fac_modo_contingencia_activo = _fac_modo_contingencia_activo
    cls._fac_guardar_modo_contingencia = _fac_guardar_modo_contingencia
    cls._fac_sync_queue_rebuild = _fac_sync_queue_rebuild
    cls._fac_sync_queue_summary = _fac_sync_queue_summary
    cls._fac_update_sync_ui = _fac_update_sync_ui
    cls._fac_retry_payload_from_record = _fac_retry_payload_from_record
    cls._fac_build_pending_data = _fac_build_pending_data
    cls._fac_save_pending_record = _fac_save_pending_record
    cls._fac_show_pending_queue = _fac_show_pending_queue
    cls._fac_retry_record = _fac_retry_record
    cls._fac_retry_selected = _fac_retry_selected
    cls._fac_retry_all_pending = _fac_retry_all_pending
    cls._afip_consultar_comprobante_wsfev1 = _afip_consultar_comprobante_wsfev1
    cls._fac_reconciliar_selected = _fac_reconciliar_selected
    cls._fac_normalize_single_record = _fac_normalize_single_record
    cls._fac_fiscal_auditoria = _fac_fiscal_auditoria
    cls._fac_cierre_fiscal_click = _fac_cierre_fiscal_click
    cls._fac_bootstrap_cierre_fiscal = _fac_bootstrap_cierre_fiscal
    cls._fac_comercial_auditoria = _fac_comercial_auditoria
    cls._fac_cierre_comercial_click = _fac_cierre_comercial_click
    cls._fact_folder_for = _fact_folder_for
    cls._fac_invalidate_runtime_caches = _fac_invalidate_runtime_caches
    cls._fac_cliente_display = _fac_cliente_display
    cls._fac_clientes_ordenados_cached = _fac_clientes_ordenados_cached
    cls._fac_apply_client_filter_now = _fac_apply_client_filter_now
    cls._fac_schedule_filtrar_combo_clientes = _fac_schedule_filtrar_combo_clientes
    cls._fac_ensure_producto_codigo_index = _fac_ensure_producto_codigo_index
    cls._fac_schedule_autocompletar_descripcion_por_codigo = _fac_schedule_autocompletar_descripcion_por_codigo
    cls._fac_render_tree_rows = _fac_render_tree_rows
    cls._fac_reportes_tab_activa = _fac_reportes_tab_activa
    cls._fac_schedule_report_generate = _fac_schedule_report_generate
    cls._fac_on_subtab_changed = _fac_on_subtab_changed
    cls._fac_iter_records_flat_cached = _fac_iter_records_flat_cached
    cls._fac_rep_record_signature = _fac_rep_record_signature
    cls._fac_clientes_vals = _fac_clientes_vals
    cls._fac_refresh_combo = _fac_refresh_combo
    cls._fac_filtrar_clientes_vals = _fac_filtrar_clientes_vals
    cls._fac_filtrar_combo_clientes = _fac_filtrar_combo_clientes
    cls._fac_limpiar_busqueda_cliente = _fac_limpiar_busqueda_cliente
    cls._fac_force_cliente_from_raw = _fac_force_cliente_from_raw
    cls._fac_resolve_cliente_emit_final = _fac_resolve_cliente_emit_final
    cls._fac_snapshot_selected_cliente = _fac_snapshot_selected_cliente
    cls._fac_on_cliente_selected = _fac_on_cliente_selected
    cls._fac_get_selected_cliente = _fac_get_selected_cliente
    cls._fac_get_selected_cliente_for_emit = _fac_get_selected_cliente_for_emit
    cls._fac_resolve_cli_for_pdf = _fac_resolve_cli_for_pdf
    cls._fact_buscar_producto_por_codigo = _fact_buscar_producto_por_codigo
    cls._fac_autocompletar_descripcion_por_codigo = _fac_autocompletar_descripcion_por_codigo
    cls._crear_tab_facturacion = _crear_tab_facturacion
    cls._fac_tipo_requiere_asociado = _fac_tipo_requiere_asociado
    cls._fac_on_tipo_changed = _fac_on_tipo_changed
    cls._fac_update_impacto_ui = _fac_update_impacto_ui
    cls._fac_get_concepto_code = _fac_get_concepto_code
    cls._fac_on_concepto_changed = _fac_on_concepto_changed
    cls._fac_add_item = _fac_add_item
    cls._fac_apply_item_fields = _fac_apply_item_fields
    cls._fac_del_item = _fac_del_item
    cls._fac_clear_items = _fac_clear_items
    cls._fac_calc_totales = _fac_calc_totales
    cls._fac_refresh_items = _fac_refresh_items
    cls._fac_load_hist = _fac_load_hist
    cls._fac_refrescar_visual_multi_pc = _fac_refrescar_visual_multi_pc
    cls._fac_show_cf = _fac_show_cf
    cls._fac_hist_selected_record = _fac_hist_selected_record
    cls._fac_hist_cliente_listbox_refrescar = _fac_hist_cliente_listbox_refrescar
    cls._fac_hist_cliente_listbox_on_select = _fac_hist_cliente_listbox_on_select
    cls._fac_hist_on_select = _fac_hist_on_select
    cls._fac_estado_desde_record = _fac_estado_desde_record
    cls._fac_emisor_snapshot = _fac_emisor_snapshot
    cls._fac_cliente_snapshot_for_record = _fac_cliente_snapshot_for_record
    cls._fac_record_to_pdf_data = _fac_record_to_pdf_data
    cls._fac_ensure_pdf_for_record = _fac_ensure_pdf_for_record
    cls._fac_reimprimir_selected_pdf = _fac_reimprimir_selected_pdf
    cls._fac_leyendas_fiscales = _fac_leyendas_fiscales
    cls._fac_usar_hist_como_asociado = _fac_usar_hist_como_asociado
    cls._fac_open_selected = _fac_open_selected
    cls._fac_send_selected = _fac_send_selected
    cls._fac_print_selected = _fac_print_selected
    cls._fac_build_data = _fac_build_data
    cls._fac_store = _fac_store
    cls._fac_rep_clientes_vals = _fac_rep_clientes_vals
    cls._fac_crear_tab_reportes = _fac_crear_tab_reportes
    cls._fac_rep_refresh_anios = _fac_rep_refresh_anios
    cls._fac_rep_years_available = _fac_rep_years_available
    cls._fac_rep_data_source = _fac_rep_data_source
    cls._fac_rep_get_records = _fac_rep_get_records
    cls._fac_rep_on_tipo_changed = _fac_rep_on_tipo_changed
    cls._fac_rep_on_vista_changed = _fac_rep_on_vista_changed
    cls._fac_rep_configure_tree = _fac_rep_configure_tree
    cls._fac_rep_metricas_registro = _fac_rep_metricas_registro
    cls._fac_rep_generar_click = _fac_rep_generar_click
    cls._fac_rep_generar = _fac_rep_generar
    cls._fac_rep_export_excel = _fac_rep_export_excel
    cls._fac_ft_parse_rango = _fac_ft_parse_rango
    cls._fac_ft_get_records = _fac_ft_get_records
    cls._fac_ft_records_norm = _fac_ft_records_norm
    cls._fac_ft_clear_tree = _fac_ft_clear_tree
    cls._fac_ft_config_tree = _fac_ft_config_tree
    cls._fac_ft_render_resumen = _fac_ft_render_resumen
    cls._fac_ft_render_iva = _fac_ft_render_iva
    cls._fac_ft_render_estado_afip = _fac_ft_render_estado_afip
    cls._fac_ft_render_tecnico = _fac_ft_render_tecnico
    cls._fac_ft_generar = _fac_ft_generar
    cls._fac_ft_export_excel = _fac_ft_export_excel
    cls._fac_ver_reportes_fiscales_tecnicos = _fac_ver_reportes_fiscales_tecnicos
    cls._fac_guardar_pdf_sin_cae = _fac_guardar_pdf_sin_cae
    cls._afip_requests_session = _afip_requests_session
    cls._afip_soap_post_requests = _afip_soap_post_requests
    cls._afip_wsaa_get_token_sign = _afip_wsaa_get_token_sign
    cls._afip_emitir_cae_wsfev1 = _afip_emitir_cae_wsfev1
    cls._fac_log_detalle = _fac_log_detalle
    cls._fac_emision_async_open = _fac_emision_async_open
    cls._fac_emision_async_update = _fac_emision_async_update
    cls._fac_emision_async_close = _fac_emision_async_close
    cls._fac_poll_emitir_async = _fac_poll_emitir_async
    cls._fac_handle_emitir_async_done = _fac_handle_emitir_async_done_v27
    cls._fac_poll_finalize_factura_async_v27 = _fac_poll_finalize_factura_async_v27
    cls._fac_post_finalize_refresh_v30 = _fac_post_finalize_refresh_v30
    cls._fac_emitir_y_guardar = _fac_emitir_y_guardar
    cls._fac_pdf_asoc_line = _fac_pdf_asoc_line
    cls._pdf_html_escape = _pdf_html_escape
    cls._fac_pdf_output_path = _fac_pdf_output_path
    cls._fac_register_pdf_output = _fac_register_pdf_output
    cls._fac_pdf = _fac_pdf
    cls._fac_pdf_profesional = _fac_pdf_profesional
    cls._fac_pdf_basico = _fac_pdf_basico


# ============================ PRO_15I patches ============================
def _pro15i_perf_record(name: str, started_at: float, *, category: str = 'reportes', extra: str = '') -> None:
    try:
        import time as _time
        from gv_core_perf import profiler as _prof
        elapsed_ms = (_time.perf_counter() - float(started_at or 0.0)) * 1000.0
        _prof().record(name, elapsed_ms, category=category, extra=extra)
    except Exception:
        pass


def _fac_rep_export_excel(self):
    """Exporta el reporte visible usando write_only para reducir tiempos con listas grandes."""
    import time as _time
    from gv_core_services import ensure_report_output_dir, export_rows_to_xlsx_fast

    started = _time.perf_counter()
    if not hasattr(self, 'fac_rep_tree'):
        return
    rows = list(getattr(self, 'fac_rep_export_rows', []) or [])
    if not rows:
        try:
            for iid in self.fac_rep_tree.get_children():
                rows.append(self.fac_rep_tree.item(iid, 'values'))
        except Exception:
            rows = []
    if not rows:
        messagebox.showwarning('Reportes', 'No hay datos para exportar.')
        return

    try:
        vista = (getattr(self, 'fac_rep_vista_var', tk.StringVar(value='Facturación')).get() or 'Facturación').strip()
    except Exception:
        vista = 'Facturación'
    try:
        tipo = (self.fac_rep_tipo_var.get() or 'Mensual').strip()
    except Exception:
        tipo = 'Mensual'

    if vista == 'Facturación':
        subcarpeta = 'FACTURACION'
    elif vista == 'Rentabilidad por período':
        subcarpeta = 'RENTABILIDAD_PERIODOS'
    elif vista == 'Rentabilidad por factura':
        subcarpeta = 'RENTABILIDAD_FACTURAS'
    elif vista == 'Rentabilidad por producto':
        subcarpeta = 'RENTABILIDAD_PRODUCTOS'
    elif vista == 'Ventas por cliente':
        subcarpeta = 'VENTAS_CLIENTES'
    elif vista == 'Ventas por producto':
        subcarpeta = 'VENTAS_PRODUCTOS'
    else:
        subcarpeta = 'VENTAS_PERIODOS'

    carpeta_reportes = ensure_report_output_dir(BASE_DIR, 'REPORTES', subcarpeta)

    def _safe_name(s: str) -> str:
        s = (s or '').strip().replace(' ', '_')
        s = re.sub(r'[^A-Za-z0-9_\-]', '', s)
        return s or 'Todos'

    try:
        cliente_sel = _safe_name(self.fac_rep_cliente_var.get())
    except Exception:
        cliente_sel = 'Todos'
    try:
        year_sel = (self.fac_rep_anio_var.get() or '').strip()
    except Exception:
        year_sel = ''

    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    vista_slug = _safe_name(vista.lower().replace('por ', '').replace('ó', 'o').replace('á', 'a').replace('í', 'i'))
    tipo_slug = 'mensual' if tipo == 'Mensual' else ('semestral' if tipo == 'Semestral' else 'anual')
    extra = f'_{tipo_slug}' if vista in ('Facturación', 'Rentabilidad por período', 'Ventas por período') else ''
    extra_year = f'_{year_sel}' if year_sel and year_sel != 'Todos' else ''
    fname = f'reporte_{vista_slug}{extra}{extra_year}_{cliente_sel}_{ts}.xlsx'
    filepath = os.path.join(carpeta_reportes, fname)

    try:
        headers = list(getattr(self, 'fac_rep_export_headers', []) or [])
        if not headers:
            headers = [self.fac_rep_tree.heading(col, 'text') for col in self.fac_rep_tree['columns']]
        export_rows_to_xlsx_fast(filepath, headers, rows, sheet_title='Reporte')
        _pro15i_perf_record('pro15i_fac_rep_export_excel', started, extra=f'rows={len(rows)}|vista={vista_slug}')
        messagebox.showinfo('Reportes', 'Reporte guardado en:\n\n' + filepath)
    except Exception as e:
        messagebox.showerror('Reportes', f'No se pudo guardar el reporte:\n\n{e}')



def _fac_ft_export_excel(self):
    import time as _time
    from gv_core_services import ensure_report_output_dir, export_rows_to_xlsx_fast

    started = _time.perf_counter()
    rows = list(getattr(self, 'fac_ft_export_rows', []) or [])
    if not rows:
        messagebox.showwarning('Reportes fiscales / técnicos', 'No hay datos para exportar.', parent=getattr(self, 'fac_ft_win', None))
        return
    carpeta = ensure_report_output_dir(BASE_DIR, 'REPORTES', 'FISCALES_TECNICOS')
    slug = sanitize_name(str(getattr(self, 'fac_ft_export_slug', 'reporte')).replace(' ', '_')) or 'reporte'
    cliente = 'Todos'
    try:
        cliente = sanitize_name(str(getattr(self, 'fac_ft_cliente_var', tk.StringVar(value='Todos')).get() or 'Todos').replace(' ', '_')) or 'Todos'
    except Exception:
        cliente = 'Todos'
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(carpeta, f'reporte_{slug}_{cliente}_{ts}.xlsx')
    headers = list(getattr(self, 'fac_ft_export_headers', []) or [])
    if not headers:
        headers = ['Columna %d' % (i + 1) for i in range(len(rows[0]))]
    try:
        export_rows_to_xlsx_fast(path, headers, rows, sheet_title='Reporte')
        _pro15i_perf_record('pro15i_fac_ft_export_excel', started, extra=f'rows={len(rows)}|slug={slug}')
        messagebox.showinfo('Reportes fiscales / técnicos', 'Reporte guardado en:\n\n' + path, parent=getattr(self, 'fac_ft_win', None))
    except Exception as exc:
        messagebox.showerror('Reportes fiscales / técnicos', f'No se pudo guardar el reporte:\n\n{exc}', parent=getattr(self, 'fac_ft_win', None))
