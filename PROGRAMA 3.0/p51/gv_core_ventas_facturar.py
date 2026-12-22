# -*- coding: utf-8 -*-
"""PASO 50 - FACTURACIÓN DIRECTA DESDE VENTAS.

Este módulo agrega el botón FACTURAR de la pestaña Ventas:

* Determina el comprobante (Factura A / B) según la condición fiscal del cliente
  y las reglas de ARCA para un emisor Responsable Inscripto.
* Pide el cobro (efectivo, transferencia, cheque, ECHEQ, combinado o sin pago)
  ANTES de emitir.
* Emite el CAE reutilizando ``_afip_emitir_cae_wsfev1``, genera el PDF con
  ``_fac_pdf`` y guarda con ``_fac_store`` (-> ``svc_factura_guardar``): es decir,
  los mismos mecanismos que usa la pestaña Facturación.
* Registra la factura en Resúmenes de Cuenta (ítem ``auto_factura``) y los pagos
  mediante ``svc_recibo_guardar`` (Caja, cheques y recibos existentes).

Diseño anti-duplicación / anti-inconsistencia:

* Si ARCA falla no se persiste NADA (ni factura, ni resumen, ni recibo, ni caja).
* Una vez obtenido el CAE cada etapa es idempotente y queda registrada en un
  archivo de pendientes (``VENTAS_FACTURAR_PENDIENTES``). Si algo falla después
  del CAE se puede REANUDAR sin volver a emitir ni duplicar movimientos.
* El recibo lleva una marca única ``[VF:<op_id>]``; antes de crear un recibo se
  verifica que no exista ya uno con esa marca.
"""
from __future__ import annotations

import copy
import json
import os
import threading
import time
import traceback
import uuid
from datetime import datetime
from queue import Empty, Queue
from typing import Any

from gv_core_config import BASE_DIR
from gv_core_utils import (
    cond_iva_normalizar,
    cuit_validar,
    es_forma_cheque,
    fmt_money_es,
    hoy_str,
    hoy_ymd,
    imprimir_pdf,
    safe_float,
    solo_digitos,
)

try:  # pragma: no cover - el log nunca debe romper la operación
    from gv_core_logs import log_event as _log_event
except Exception:  # pragma: no cover
    _log_event = None

import gv_core_services as _svc

try:  # La interfaz sólo se necesita al construir ventanas.
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import messagebox, ttk
except Exception:  # pragma: no cover
    tk = None  # type: ignore
    tkfont = None  # type: ignore
    messagebox = None  # type: ignore
    ttk = None  # type: ignore


VERSION_PASO = 'PASO50_FACTURAR_DIRECTO_DESDE_VENTAS'
PENDIENTES_DIRNAME = 'VENTAS_FACTURAR_PENDIENTES'
JOURNAL_FILENAME = 'VENTAS_FACTURAR_JOURNAL.jsonl'

# Alícuotas de IVA que ARCA/WSFE acepta. Fuera de esta lista el programa
# existente cae silenciosamente en 21 %, por eso se valida antes de emitir.
ALICUOTAS_VALIDAS = (0.0, 2.5, 5.0, 10.5, 21.0, 27.0)

# Emisor: Responsable Inscripto. Reglas ARCA (comprobantes clase A/B):
#   RI -> A | Monotributo -> A (RG 5022/2021, con la leyenda correspondiente)
#   Exento / Consumidor Final / No alcanzado / No categorizado -> B
# Valores de CondicionIVAReceptorId (RG 5616): 1 RI, 4 Exento, 5 Cons. Final,
# 6 Monotributo, 7 Sujeto no categorizado, 15 IVA no alcanzado.
TIPO_POR_CONDICION: dict[str, tuple[str, int]] = {
    'Responsable Inscripto': ('Factura A', 1),
    'Monotributo': ('Factura A', 6),
    'Exento': ('Factura B', 4),
    'Consumidor Final': ('Factura B', 5),
    'IVA No Alcanzado': ('Factura B', 15),
    'No Categorizado': ('Factura B', 7),
}
CONDICIONES_QUE_EXIGEN_CUIT = ('Responsable Inscripto', 'Monotributo', 'Exento', 'IVA No Alcanzado', 'No Categorizado')
LEYENDA_MONOTRIBUTO = 'Receptor del comprobante - Responsable Monotributo'

ESTADO_PENDIENTE = 'PENDIENTE'
ESTADO_PARCIAL = 'PARCIALMENTE PAGADA'
ESTADO_CANCELADA = 'CANCELADA'

MEDIOS_PAGO = ('Efectivo', 'Transferencia', 'Cheque', 'ECHEQ')


# ----------------------------------------------------------------------------
# Utilidades generales
# ----------------------------------------------------------------------------
def _log(msg: str, detalle: str = '', level: str = 'INFO') -> None:
    try:
        if _log_event is not None:
            _log_event('VENTAS_FACTURAR', msg, detalle=detalle, level=level)
    except Exception:
        pass


def _r2(v: Any) -> float:
    try:
        return round(float(v or 0.0), 2)
    except Exception:
        return 0.0


def _nuevo_op_id() -> str:
    return 'VF-' + datetime.now().strftime('%Y%m%d-%H%M%S') + '-' + uuid.uuid4().hex[:6]


def _pendientes_dir() -> str:
    path = os.path.join(BASE_DIR, PENDIENTES_DIRNAME)
    os.makedirs(path, exist_ok=True)
    return path


def _journal(op_id: str, etapa: str, **extra: Any) -> None:
    """Línea de auditoría técnica (append-only). Nunca interrumpe el flujo."""
    try:
        row = {'ts': datetime.now().isoformat(timespec='seconds'), 'op': op_id, 'etapa': etapa}
        row.update(extra)
        with open(os.path.join(BASE_DIR, JOURNAL_FILENAME), 'a', encoding='utf-8') as fh:
            fh.write(json.dumps(row, ensure_ascii=False, default=str) + '\n')
    except Exception:
        pass


def guardar_pendiente(plan: dict) -> None:
    """Persiste el plan para poder reanudar después de obtener el CAE."""
    try:
        path = os.path.join(_pendientes_dir(), f"{plan['op_id']}.json")
        tmp = path + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(plan, fh, ensure_ascii=False, indent=1, default=str)
        os.replace(tmp, path)
    except Exception as exc:
        _log('No se pudo guardar el archivo de pendientes', detalle=f'{type(exc).__name__}: {exc}', level='ERROR')


def borrar_pendiente(op_id: str) -> None:
    try:
        path = os.path.join(_pendientes_dir(), f'{op_id}.json')
        if os.path.exists(path):
            os.replace(path, path + '.completado')
    except Exception:
        pass


def listar_pendientes() -> list[dict]:
    out: list[dict] = []
    try:
        base = _pendientes_dir()
        for name in sorted(os.listdir(base)):
            if not name.endswith('.json'):
                continue
            try:
                with open(os.path.join(base, name), 'r', encoding='utf-8') as fh:
                    plan = json.load(fh)
                if isinstance(plan, dict) and plan.get('op_id') and plan.get('stage') not in (None, 'NUEVO', 'COMPLETO'):
                    out.append(plan)
            except Exception:
                continue
    except Exception:
        pass
    return out


# ----------------------------------------------------------------------------
# Condición fiscal -> comprobante
# ----------------------------------------------------------------------------
def normalizar_condicion(txt: Any) -> str:
    base = cond_iva_normalizar(str(txt or ''))
    low = str(base or '').strip().lower()
    if not low:
        return ''
    if low in ('ri',) or 'inscript' in low:
        return 'Responsable Inscripto'
    if 'monotrib' in low:
        return 'Monotributo'
    if 'exento' in low:
        return 'Exento'
    if 'no alcanzad' in low:
        return 'IVA No Alcanzado'
    if 'no categ' in low:
        return 'No Categorizado'
    if 'exterior' in low:
        return 'Cliente del Exterior'
    if 'consumidor' in low or low == 'cf':
        return 'Consumidor Final'
    return str(base)


def cliente_consumidor_final() -> dict:
    return {
        'nombre': 'CONSUMIDOR FINAL', 'cuit': '0', 'direccion': '', 'localidad': '',
        'provincia': '', 'cond_iva': 'Consumidor Final', 'email': '', 'telefono': '',
    }


def resolver_comprobante(cli: dict | None) -> dict:
    """Determina tipo de comprobante y datos de receptor para ARCA.

    ``cli`` None => Consumidor Final anónimo (sin cliente seleccionado).
    Devuelve ``{'ok': bool, 'error': str, 'tipo', 'cond', 'cond_id', 'doc_tipo',
    'doc_nro', 'cuit', 'anonimo', 'motivo', 'leyenda'}``.
    """
    res: dict[str, Any] = {
        'ok': False, 'error': '', 'tipo': '', 'cond': '', 'cond_id': 0,
        'doc_tipo': 99, 'doc_nro': 0, 'cuit': '', 'anonimo': cli is None,
        'motivo': '', 'leyenda': '',
    }
    if cli is None:
        res.update(ok=True, tipo='Factura B', cond='Consumidor Final', cond_id=5,
                   motivo='Sin cliente seleccionado: Consumidor Final -> Factura B')
        return res

    nombre = str(cli.get('nombre', '') or '').strip()
    if not nombre:
        res['error'] = 'El cliente no tiene nombre o razón social.'
        return res
    cuit = solo_digitos(cli.get('cuit', ''))
    cond = normalizar_condicion(cli.get('cond_iva', ''))
    if not cond:
        # Cliente sin condición cargada: sólo se asume Consumidor Final si tampoco
        # tiene CUIT. Con CUIT hay que decidir A o B y no se puede adivinar.
        if cuit:
            res['error'] = (f'El cliente «{nombre}» tiene CUIT pero no tiene cargada la condición frente al IVA.\n\n'
                            'Completala en la pestaña Clientes para poder determinar el tipo de comprobante.')
            return res
        cond = 'Consumidor Final'
    if cond == 'Cliente del Exterior':
        res['error'] = ('Los clientes del exterior requieren Factura E (exportación), que no se emite desde Ventas.\n\n'
                        'Usá la pestaña Facturación para este cliente.')
        return res
    if cond not in TIPO_POR_CONDICION:
        res['error'] = f'La condición fiscal «{cond}» del cliente no está contemplada para emisión directa.'
        return res
    tipo, cond_id = TIPO_POR_CONDICION[cond]

    doc_tipo, doc_nro = 99, 0
    if cond in CONDICIONES_QUE_EXIGEN_CUIT:
        if len(cuit) != 11:
            res['error'] = (f'El cliente «{nombre}» es {cond} y requiere un CUIT de 11 dígitos para facturar.\n\n'
                            'Corregilo en la pestaña Clientes.')
            return res
        ok_cuit, msg = cuit_validar(cuit)
        if not ok_cuit:
            res['error'] = f'El CUIT del cliente «{nombre}» no es válido: {msg}\n\nCorregilo en la pestaña Clientes.'
            return res
        doc_tipo, doc_nro = 80, int(cuit)
    else:  # Consumidor Final registrado
        if len(cuit) == 11:
            ok_cuit, _msg = cuit_validar(cuit)
            if ok_cuit:
                doc_tipo, doc_nro = 80, int(cuit)
            # CUIT inválido en un Consumidor Final: se factura como CF anónimo
            # frente a ARCA, pero la factura igual queda en el resumen del cliente.

    leyenda = LEYENDA_MONOTRIBUTO if cond == 'Monotributo' else ''
    motivo = f'{cond} -> {tipo}'
    res.update(ok=True, tipo=tipo, cond=cond, cond_id=cond_id, doc_tipo=doc_tipo,
               doc_nro=doc_nro, cuit=cuit, motivo=motivo, leyenda=leyenda)
    return res


# ----------------------------------------------------------------------------
# Ítems y totales
# ----------------------------------------------------------------------------
class _VarShim:
    def __init__(self, value: Any = '0'):
        self._v = value

    def get(self) -> Any:
        return self._v


class _TotalesShim:
    def __init__(self, items: list[dict]):
        self.fac_items = items
        self.fac_iva_var = _VarShim('0')


# ----------------------------------------------------------------------------
# IVA de la venta: cambio manual, independiente de lo que venga de la lista de precios
# ----------------------------------------------------------------------------
IVA_SEGUN_LISTA = 'Según lista'
OPCIONES_IVA = (IVA_SEGUN_LISTA, '0%', '2,5%', '5%', '10,5%', '21%', '27%')


def texto_pct(pct: Any) -> str:
    return f'{float(pct or 0):g}'.replace('.', ',') + '%'


def pct_desde_texto(txt: Any) -> float | None:
    """'10,5%' -> 10.5 ; 'Según lista' o vacío -> None."""
    t = str(txt or '').strip().replace('%', '').replace(',', '.')
    if not t or t.lower().startswith('seg'):
        return None
    try:
        return float(t)
    except Exception:
        return None


def _registrar_lista(it: dict) -> None:
    """Anota el IVA con el que llegó el artículo desde la lista (una sola vez)."""
    if 'iva_origen' not in it:
        it['iva_pct_lista'] = float(it.get('iva_pct', 0) or 0)
        it['iva_origen'] = 'lista'


def aplicar_iva_venta(items: list[dict], modo: Any) -> None:
    """Fija el IVA de TODOS los artículos (selector 'IVA de la venta'). 'Según lista' vuelve a lo original.
    El precio sin IVA no cambia: solo el IVA y el total."""
    pct = pct_desde_texto(modo)
    for it in items:
        _registrar_lista(it)
        if pct is None:
            it['iva_pct'] = float(it['iva_pct_lista'])
            it['iva_origen'] = 'lista'
        else:
            it['iva_pct'] = float(pct)
            it['iva_origen'] = 'venta'


def normalizar_iva_carrito(items: list[dict], modo: Any) -> bool:
    """Se ejecuta en cada refresco: anota artículos nuevos y, si hay un IVA de venta elegido, se lo aplica a los
    que llegaron después (sin pisar los que se cambiaron a mano uno por uno)."""
    pct = pct_desde_texto(modo)
    cambio = False
    for it in items:
        nuevo = 'iva_origen' not in it
        _registrar_lista(it)
        if pct is not None and it.get('iva_origen') == 'lista' and nuevo and abs(float(it['iva_pct']) - pct) > 1e-9:
            it['iva_pct'] = float(pct)
            it['iva_origen'] = 'venta'
            cambio = True
    return cambio


def cambiar_iva_item(it: dict, pct: float | None) -> None:
    """IVA de un solo artículo. ``None`` = el de la lista (queda fijado a mano para que el selector general no lo pise)."""
    _registrar_lista(it)
    it['iva_pct'] = float(it['iva_pct_lista'] if pct is None else pct)
    it['iva_origen'] = 'manual'


def hay_iva_modificado(items: list[dict]) -> bool:
    for it in items or []:
        lista = it.get('iva_pct_lista', it.get('iva_pct', 0))
        if abs(float(it.get('iva_pct', 0) or 0) - float(lista or 0)) > 1e-9:
            return True
    return False


def descripcion_iva_modificado(items: list[dict]) -> str:
    """Ej.: 'IVA modificado a mano: 10,5% (3 de 5 artículos)'. Vacío si no hay cambios."""
    mod = [it for it in (items or [])
           if abs(float(it.get('iva_pct', 0) or 0) - float(it.get('iva_pct_lista', it.get('iva_pct', 0)) or 0)) > 1e-9]
    if not mod:
        return ''
    tasas = sorted({float(it.get('iva_pct', 0) or 0) for it in mod})
    return f"IVA modificado a mano: {' / '.join(texto_pct(t) for t in tasas)} ({len(mod)} de {len(items)} artículos)"


def normalizar_items(ventas_items: list[dict] | None) -> tuple[list[dict], str]:
    """Copia ítems del carrito al formato de Facturación y valida."""
    out: list[dict] = []
    for idx, it in enumerate(list(ventas_items or []), 1):
        if not isinstance(it, dict):
            continue
        try:
            qty = float(it.get('qty', 1) or 1)
            unit = float(it.get('unit', 0) or 0)
            pct = float(it.get('iva_pct', 0) or 0)
        except Exception:
            return [], f'El artículo {idx} tiene valores numéricos inválidos.'
        desc = str(it.get('desc', '') or it.get('codigo', '') or '').strip() or 'Artículo'
        if qty <= 0:
            return [], f'El artículo «{desc}» tiene cantidad cero o negativa.'
        if unit < 0:
            return [], f'El artículo «{desc}» tiene precio negativo.'
        if not any(abs(pct - a) < 1e-6 for a in ALICUOTAS_VALIDAS):
            return [], (f'El artículo «{desc}» tiene una alícuota de IVA de {pct:g}% que ARCA no admite.\n'
                        'Alícuotas válidas: 0, 2,5, 5, 10,5, 21 y 27 %.')
        out.append({
            'codigo': str(it.get('codigo', '') or ''),
            'producto_id': int(it.get('producto_id') or 0) or None,
            'desc': desc,
            'um': 'UNIDAD', 'um_desc': 'Unidad',
            'qty': qty, 'unit': unit, 'iva_pct': pct,
            'iva_pct_lista': float(it.get('iva_pct_lista', pct) or 0),
        })
    if not out:
        return [], 'No hay artículos cargados en Ventas.'
    return out, ''


def calcular_totales(items: list[dict]) -> dict:
    """Totales con el MISMO cálculo que usa Facturación (``_fac_calc_totales``)."""
    from gv_core_facturacion import _fac_calc_totales
    neto, iva, total, detalle = _fac_calc_totales(_TotalesShim(items))
    pcts = {round(float(d['pct']), 6) for d in detalle if abs(float(d.get('base', 0))) > 0}
    if len(pcts) == 1:
        iva_pct = float(next(iter(pcts)))
    elif neto > 0:
        # Alícuotas mezcladas: el ítem de cuenta corriente se guarda como
        # neto * (1 + pct/100); con la alícuota efectiva el bruto coincide con el total.
        iva_pct = round(iva / neto * 100.0, 8)
    else:
        iva_pct = 0.0
    return {'neto': _r2(neto), 'iva': _r2(iva), 'total': _r2(total), 'detalle': detalle, 'iva_pct': iva_pct}


def estado_pago(total: float, pagado: float) -> str:
    total = _r2(total)
    pagado = _r2(pagado)
    if pagado <= 0.004:
        return ESTADO_PENDIENTE
    if pagado + 0.01 >= total:
        return ESTADO_CANCELADA
    return ESTADO_PARCIAL


# ----------------------------------------------------------------------------
# Validación de pagos
# ----------------------------------------------------------------------------
def validar_pagos(pagos: list[dict], total: float, *, anonimo: bool) -> str:
    """Devuelve '' si es válido o el texto del error."""
    total = _r2(total)
    suma = 0.0
    for p in pagos or []:
        m = _r2(p.get('monto'))
        if m <= 0:
            return 'Hay un pago con importe cero o negativo.'
        if str(p.get('forma_pago', '')) not in MEDIOS_PAGO:
            return f"Medio de pago desconocido: {p.get('forma_pago')}"
        if es_forma_cheque(str(p.get('forma_pago', ''))):
            if not str(p.get('cheque_numero', '') or '').strip() or not str(p.get('cheque_banco', '') or '').strip():
                return 'Los cheques / ECHEQ requieren número y banco.'
        suma += m
    suma = _r2(suma)
    if suma > total + 0.01:
        return 'Los pagos superan el total de la factura.'
    if anonimo and abs(suma - total) > 0.01:
        return ('Sin un cliente seleccionado la factura no puede quedar con saldo pendiente.\n\n'
                'Cobrá el total o seleccioná un cliente de la lista.')
    return ''


# ----------------------------------------------------------------------------
# Datos de la factura (equivalente a _fac_build_data pero sin leer widgets)
# ----------------------------------------------------------------------------
def armar_data_factura(plan: dict, resp: dict) -> dict:
    cli = dict(plan['cli_fiscal'])
    tot = plan['tot']
    comp = plan['comp']
    tal = plan.get('talonario') or {}
    cae = str(resp.get('cae', '') or '')
    resultado = str(resp.get('resultado', '') or '').strip().upper()
    estado = 'AUTORIZADO' if cae else ('PENDIENTE' if resultado == 'P' else 'RECHAZADO')
    ahora = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    raw = cli.get('nombre', '')
    if solo_digitos(cli.get('cuit', '')) not in ('', '0'):
        raw = f"{cli.get('nombre', '')} | CUIT: {cli.get('cuit', '')}"
    return {
        'fecha': plan['fecha'],
        'concepto': 1,
        'periodo_desde': '', 'periodo_hasta': '', 'vto_pago': '',
        'cond_venta': plan['cond_venta'],
        'impactar_ctacte': bool(plan['impactar_ctacte']),
        'impactar_caja': bool(plan['impactar_caja']),
        'tipo': comp['tipo'],
        'pto_vta': str(resp.get('pto_vta', '') or tal.get('pto_vta', '')),
        'talonario_id': str(tal.get('id', '') or ''),
        'talonario_nombre': str(tal.get('nombre', '') or ''),
        'nro': str(resp.get('cbte_nro', '') or ''),
        'cae': cae,
        'cae_vto': str(resp.get('cae_vto', '') or ''),
        'estado': estado,
        'afip_resultado': resultado,
        'afip_reproceso': str(resp.get('reproceso', '') or ''),
        'afip_observaciones': list(resp.get('observaciones') or []),
        'afip_eventos': list(resp.get('eventos') or []),
        'sync_mode': 'ONLINE',
        'afip_sync_pending': False,
        'afip_sync_estado': 'SINCRONIZADO',
        'afip_sync_error': '',
        'afip_sync_intentos': 1,
        'afip_sync_ultimo_intento': ahora,
        'afip_sync_historial': [{'fecha': ahora, 'accion': 'EMISION_OK', 'detalle': f'CAE {cae} (VENTAS {plan["op_id"]})'}],
        'afip_reconciliacion_estado': 'OK',
        'afip_reconciliacion_detalle': 'Comprobante emitido y autorizado por AFIP desde Ventas.',
        'afip_reconciliacion_fecha': ahora,
        'contingencia_manual': False,
        'iva_pct': float(tot['iva_pct']),
        'iva_detalle': copy.deepcopy(tot['detalle']),
        'neto': float(tot['neto']),
        'iva': float(tot['iva']),
        'total': float(tot['total']),
        'items': [{k: v for k, v in it.items() if k != 'iva_pct_lista'} for it in copy.deepcopy(plan['items'])],
        '_cliente_emitido_raw': raw,
        '_cliente_emitido_snapshot': cli,
        'asoc': None,
        'origen_ventas_op': plan['op_id'],
    }


def etiqueta_factura(rec: dict) -> str:
    try:
        return _svc._venta_ctacte_label(rec)
    except Exception:
        return f"{rec.get('tipo', '')} {rec.get('pto_vta', '')}-{rec.get('nro', '')}".strip()


def buscar_factura_guardada(app: Any, tipo: str, pto_vta: Any, nro: Any, cae: str) -> dict | None:
    """Busca un comprobante ya guardado (misma identidad fiscal y CAE)."""
    def _n(v: Any) -> int:
        try:
            return int(solo_digitos(str(v or '0')) or 0)
        except Exception:
            return 0
    root = getattr(app, 'facturas', {}) or {}
    rows: list[dict] = list(root.get('consumidor_final', []) or [])
    for lst in (root.get('clientes', {}) or {}).values():
        rows.extend(list(lst or []))
    for rec in rows:
        if not isinstance(rec, dict):
            continue
        if (str(rec.get('tipo', '')).strip().casefold() == str(tipo).strip().casefold()
                and _n(rec.get('pto_vta')) == _n(pto_vta) and _n(rec.get('nro')) == _n(nro)
                and str(rec.get('cae', '') or '').strip() == str(cae or '').strip() and str(cae or '').strip()):
            return rec
    return None


# ----------------------------------------------------------------------------
# Resumen de cuenta
# ----------------------------------------------------------------------------
def asegurar_item_ctacte(app: Any, key: str, rec: dict) -> dict:
    """Garantiza UN ítem de resumen para la factura ``rec`` (sin duplicar).

    ``svc_factura_guardar`` ya lo crea cuando el cliente tiene CUIT. Para clientes
    sin CUIT (clave interna) lo crea este método con el mismo formato.
    Devuelve ``{'item': dict, 'creado': bool}``.
    """
    obj = app._res_get_obj(key)
    obj.setdefault('items', [])
    rid = int(rec.get('id', 0) or 0)
    for it in obj['items']:
        try:
            if int(it.get('origen_factura_id', 0) or 0) == rid and rid > 0:
                return {'item': it, 'creado': False}
        except Exception:
            continue
    meta = app.resumenes.setdefault('_meta', {})
    meta.setdefault('next_item_id', 1)
    iid = int(meta.get('next_item_id', 1) or 1)
    meta['next_item_id'] = iid + 1
    item = {
        'id': iid, 'orden': '', 'factura': etiqueta_factura(rec),
        'fecha': str(rec.get('fecha', '') or hoy_str()),
        'monto': float(rec.get('neto', 0) or 0), 'iva_pct': float(rec.get('iva_pct', 0) or 0),
        'paid': False, 'stmt_num': None, 'auto_factura': True, 'origen_tipo': 'FACTURA',
        'origen_factura_id': rid, 'origen_comprobante': str(rec.get('tipo', '') or ''),
        'cae': str(rec.get('cae', '') or ''), 'total_factura': float(rec.get('total', 0) or 0),
        'linked_recibo': None, 'origen': 'VENTAS',
    }
    obj['items'].append(item)
    return {'item': item, 'creado': True}


def _persistir_resumen(app: Any, key: str) -> None:
    payload = _svc._collection_payload_for_persist(app, 'resumenes', key)
    _svc._persist_payloads(app, {'resumenes': payload})


def _bruto_item(app: Any, key: str, item: dict) -> float:
    return _r2(_svc._recibo_item_total_bruto(app._res_get_obj(key), item))


def _pagado_item(item: dict) -> float:
    return _r2(_svc._recibo_item_pagado_monto(item))


def buscar_recibo_por_marca(app: Any, key: str, marca: str) -> dict | None:
    try:
        lista = list(((getattr(app, 'recibos', {}) or {}).get('clientes', {}) or {}).get(key, []) or [])
    except Exception:
        return None
    for r in lista:
        if isinstance(r, dict) and marca in str(r.get('observaciones', '') or ''):
            return r
    return None


# ----------------------------------------------------------------------------
# Fase 1: ARCA (sólo red; no toca datos locales)
# ----------------------------------------------------------------------------
def payload_arca(plan: dict) -> dict:
    comp = plan['comp']
    tot = plan['tot']
    fch = datetime.strptime(plan['fecha'], '%d/%m/%Y').strftime('%Y%m%d')
    return {
        'tipo_cbte': comp['tipo'],
        'concepto': 1,
        'pto_vta': int((plan.get('talonario') or {}).get('pto_vta') or 0),
        'doc_tipo': int(comp['doc_tipo']),
        'doc_nro': int(comp['doc_nro']),
        'cond_iva_receptor_id': int(comp['cond_id']),
        'imp_total': float(tot['total']),
        'imp_neto': float(tot['neto']),
        'imp_iva': float(tot['iva']),
        'iva_pct': float(tot['iva_pct']),
        'iva_detalle': copy.deepcopy(tot['detalle']),
        'fch_cbte': fch,
        'cbtes_asoc': None,
        'fch_serv_desde': None, 'fch_serv_hasta': None, 'fch_vto_pago': None,
    }


def fase_arca(app: Any, plan: dict) -> dict:
    """Solicita el CAE. Devuelve ``{'ok': True, 'resp': ...}`` o ``{'ok': False, 'error': ...}``.

    No modifica ningún dato local: si falla, el sistema queda exactamente igual.
    """
    op = plan['op_id']
    _journal(op, 'ARCA_SOLICITA', tipo=plan['comp']['tipo'], total=plan['tot']['total'])
    try:
        resp = app._afip_emitir_cae_wsfev1(**payload_arca(plan))
    except Exception as exc:
        _journal(op, 'ARCA_ERROR', error=str(exc))
        _log('ARCA rechazó o falló la emisión desde Ventas', detalle=f'{op}: {exc}', level='ERROR')
        return {'ok': False, 'error': str(exc), 'traceback': traceback.format_exc()}
    if not str((resp or {}).get('cae', '') or '').strip():
        _journal(op, 'ARCA_SIN_CAE', resp=str(resp))
        return {'ok': False, 'error': 'ARCA no devolvió CAE.', 'traceback': ''}
    _journal(op, 'ARCA_OK', cae=resp.get('cae'), nro=resp.get('cbte_nro'), pto_vta=resp.get('pto_vta'))
    return {'ok': True, 'resp': dict(resp)}


def registrar_resultado_arca(plan: dict, resp: dict) -> None:
    """Fija en el plan el resultado de ARCA y lo persiste ANTES de seguir."""
    plan['resp'] = dict(resp)
    plan['data'] = armar_data_factura(plan, resp)
    plan['stage'] = 'CAE_OK'
    guardar_pendiente(plan)


# ----------------------------------------------------------------------------
# Fase 2: registro local (idempotente, reanudable)
# ----------------------------------------------------------------------------
def fase_registro(app: Any, plan: dict, progress=None) -> dict:
    """PDF + guardado + resumen + cobro. Cada etapa se puede repetir sin duplicar."""
    op = plan['op_id']

    def _prog(titulo: str, detalle: str = '') -> None:
        try:
            if progress:
                progress(titulo, detalle)
        except Exception:
            pass

    data = plan['data']
    cli_fiscal = plan['cli_fiscal']
    warnings: list[str] = list(plan.get('warnings') or [])
    result: dict[str, Any] = {'ok': False, 'stage': plan.get('stage'), 'error': '', 'warnings': warnings}

    # ---- 1) PDF + guardado de la factura ---------------------------------
    rec = None
    if plan.get('rec_id'):
        rec = _buscar_por_id(app, int(plan['rec_id']))
    if rec is None:
        rec = buscar_factura_guardada(app, data['tipo'], data['pto_vta'], data['nro'], data['cae'])
    if rec is None:
        _prog('Generando comprobante…', 'Creando el PDF de la factura…')
        pdf = str(plan.get('pdf') or '')
        if not pdf or not os.path.exists(pdf):
            try:
                pdf = app._fac_pdf(cli_fiscal, data)
                plan['pdf_error'] = ''
            except Exception as exc:
                pdf = ''
                plan['pdf_error'] = str(exc)
                _log('Falló el PDF de la factura de Ventas', detalle=f'{op}: {exc}', level='ERROR')
        plan['pdf'] = pdf
        _prog('Guardando factura…', 'Registrando la factura, el stock y la cuenta corriente…')
        data_store = dict(data)
        data_store['_defer_ui_refresh'] = True
        data_store.pop('_fac_skip_register_pdf_output', None)
        try:
            store = app._fac_store(cli_fiscal, data_store, pdf)
        except Exception as exc:
            plan['stage'] = 'CAE_OK'
            guardar_pendiente(plan)
            _journal(op, 'STORE_ERROR', error=str(exc))
            result.update(ok=False, stage='GUARDADO', error=str(exc), traceback=traceback.format_exc())
            return result
        rec = (store or {}).get('record') or {}
        for w in list((store or {}).get('warnings') or []):
            if w not in warnings:
                warnings.append(w)
    plan['rec_id'] = int(rec.get('id', 0) or 0)
    plan['rec_label'] = etiqueta_factura(rec)
    if rec.get('origen_ventas') != op:      # marca para el Historial de ventas
        rec['origen_ventas'] = op
        try:
            _svc._persist_payloads(app, {'facturas': app.facturas})
        except Exception as exc:
            warnings.append(f'No se pudo marcar la factura para el historial: {exc}')
    plan['stage'] = 'GUARDADA'
    guardar_pendiente(plan)
    _journal(op, 'FACTURA_GUARDADA', rec_id=plan['rec_id'], label=plan['rec_label'])

    # El PDF se registra en los archivos generados (hilo principal en producción;
    # acá es una operación liviana y tolerante a fallos).
    try:
        if plan.get('pdf') and hasattr(app, '_fac_register_pdf_output'):
            app._fac_register_pdf_output(cli_fiscal, data, plan['pdf'])
    except Exception:
        pass

    # ---- 2) Resumen de cuenta (cliente cargado o cuenta interna CONSUMIDOR FINAL) ----
    item = None
    key = str(plan.get('rec_key') or plan.get('cli_key') or '')
    if key:
        _prog('Registrando en Resumen de Cuenta…', 'Verificando que la factura figure una sola vez…')
        try:
            asegurado = asegurar_item_ctacte(app, key, rec)
            item = asegurado['item']
            if asegurado['creado']:
                _persistir_resumen(app, key)
            # Alícuotas mezcladas: el bruto del ítem debe coincidir con el total.
            bruto = _bruto_item(app, key, item)
            if abs(bruto - _r2(rec.get('total'))) > 0.011 and not _pagado_item(item):
                item['monto'] = float(rec.get('neto', 0) or 0)
                item['iva_pct'] = float(plan['tot']['iva_pct'])
                _persistir_resumen(app, key)
            plan['item_id'] = int(item.get('id', 0) or 0)
            if item.get('venta_op') != op:
                item['venta_op'] = op
                _persistir_resumen(app, key)
        except Exception as exc:
            plan['stage'] = 'GUARDADA'
            guardar_pendiente(plan)
            _journal(op, 'CTACTE_ERROR', error=str(exc))
            result.update(ok=False, stage='RESUMEN', error=str(exc), traceback=traceback.format_exc())
            return result
        plan['stage'] = 'CTACTE_OK'
        guardar_pendiente(plan)
        _journal(op, 'CTACTE_OK', item_id=plan['item_id'])

    # ---- 3) Cobro ----------------------------------------------------------
    pagos = list(plan.get('pagos') or [])
    total = _r2(rec.get('total'))
    pagado = 0.0
    if pagos:
        _prog('Registrando cobro…', 'Generando el recibo y registrando Caja / cheques…')
        try:
            pagado = _cobro_cliente(app, plan, rec, item, warnings, result)
        except Exception as exc:
            _journal(op, 'COBRO_ERROR', error=str(exc))
            result.update(ok=False, stage='COBRO', error=str(exc), traceback=traceback.format_exc())
            return result
    elif key and item is not None:
        pagado = _pagado_item(item)

    plan['stage'] = 'COMPLETO'
    plan['pagado'] = _r2(pagado)
    guardar_pendiente(plan)
    borrar_pendiente(op)
    _journal(op, 'COMPLETO', pagado=plan['pagado'], total=total)
    pagado = _r2(pagado)
    result.update(
        ok=True, stage='COMPLETO', rec=rec, pdf=plan.get('pdf', ''), pdf_error=plan.get('pdf_error', ''),
        total=total, pagado=pagado, saldo=_r2(max(0.0, total - pagado)),
        estado_pago=estado_pago(total, pagado), recibo=plan.get('recibo'), warnings=warnings,
        label=plan.get('rec_label', ''),
    )
    return result


def _buscar_por_id(app: Any, rid: int) -> dict | None:
    root = getattr(app, 'facturas', {}) or {}
    rows: list[dict] = list(root.get('consumidor_final', []) or [])
    for lst in (root.get('clientes', {}) or {}).values():
        rows.extend(list(lst or []))
    for rec in rows:
        try:
            if int(rec.get('id', 0) or 0) == int(rid):
                return rec
        except Exception:
            continue
    return None


def _cobro_cliente(app: Any, plan: dict, rec: dict, item: dict | None, warnings: list, result: dict) -> float:
    """Recibo imputado al ítem de la factura (usa svc_recibo_guardar)."""
    key = str(plan.get('rec_key') or plan['cli_key'])
    marca = f"[{plan['op_id']}]"
    existente = buscar_recibo_por_marca(app, key, marca)
    if existente is not None:
        # Reanudación: el recibo ya se creó en un intento anterior. No se repite.
        plan['recibo'] = {'numero': existente.get('numero'), 'ruta_pdf': existente.get('pdf_path', '')}
        return _pagado_item(item) if item is not None else 0.0
    if item is None:
        raise ValueError('No se encontró el ítem de la factura en el Resumen de Cuenta.')
    pagos = copy.deepcopy(list(plan['pagos']))
    for p in pagos:
        p['fecha'] = plan['fecha']
    label = plan.get('rec_label') or etiqueta_factura(rec)
    res = _svc.svc_recibo_guardar(
        app,
        sel_norm=key,
        cliente=plan.get('rec_cliente') or plan['cliente'],
        pagos_actuales=pagos,
        fecha=plan['fecha'],
        observaciones=f'Cobro de {label} {marca}',
        aplicado_a=[{'item_id': int(item['id']), 'tipo': 'FACTURA', 'numero': label}],
    )
    for w in list(res.get('warnings') or []):
        warnings.append(w)
    recibo = res.get('recibo') or {}
    plan['recibo'] = {'numero': recibo.get('numero'), 'ruta_pdf': res.get('ruta_pdf', '')}
    item2 = None
    for it in app._res_get_obj(key).get('items', []):
        if int(it.get('id', 0) or 0) == int(item['id']):
            item2 = it
            break
    return _pagado_item(item2 if item2 is not None else item)


# ----------------------------------------------------------------------------
# Armado del plan (lógica sin interfaz)
# ----------------------------------------------------------------------------
def buscar_cliente_exacto(app: Any, nombre: str) -> dict | None:
    nombre = str(nombre or '').strip().casefold()
    if not nombre:
        return None
    for c in list(getattr(app, 'clientes', []) or []):
        if isinstance(c, dict) and str(c.get('nombre', '') or '').strip().casefold() == nombre:
            return c
    return None


def elegir_talonarios(app: Any, tipo: str) -> list[dict]:
    try:
        tals = list(app._fac_talonarios_para_tipo(tipo) or [])
    except Exception:
        tals = []
    return [t for t in tals if int(t.get('pto_vta', 0) or 0) > 0]


CF_KEY = 'consumidor_final'


def cuenta_consumidor_final(app: Any) -> tuple[str, dict]:
    """Cuenta donde se registran recibos del consumidor final casual.

    Si en Clientes existe uno llamado CONSUMIDOR FINAL se usa ese (así sus recibos se ven en la pestaña
    Recibos); si no, una cuenta interna estable ('consumidor_final'). No se crea ningún cliente.
    """
    cli = buscar_cliente_exacto(app, 'CONSUMIDOR FINAL')
    if cli is not None:
        try:
            key = str(app._cli_key_for_record(cli, ensure=True) or '').strip()
        except Exception:
            key = solo_digitos(cli.get('cuit', ''))
        if key:
            return key, cli
    return CF_KEY, {'nombre': 'CONSUMIDOR FINAL', 'cuit': '', '_uid': CF_KEY, 'cond_iva': 'Consumidor Final',
                    'direccion': '', 'localidad': '', 'provincia': '', 'email': '', 'telefono': ''}


def armar_plan(app: Any, ventas_items: list[dict], nombre_cliente: str) -> dict:
    """Valida todo lo previo a mostrar la ventana de cobro.

    Devuelve ``{'ok': True, 'plan': {...}}`` o ``{'ok': False, 'error': str}``.
    """
    items, err = normalizar_items(ventas_items)
    if err:
        return {'ok': False, 'error': err}
    nombre = str(nombre_cliente or '').strip()
    cliente = buscar_cliente_exacto(app, nombre) if nombre else None
    if nombre and cliente is None:
        return {'ok': False, 'error': ('El cliente escrito no coincide con un cliente existente.\n\n'
                                       'Elegilo desde el buscador o dejá el campo vacío para facturar a Consumidor Final.')}
    comp = resolver_comprobante(cliente)
    if not comp['ok']:
        return {'ok': False, 'error': comp['error']}
    tot = calcular_totales(items)
    if tot['total'] <= 0:
        return {'ok': False, 'error': 'El total de la venta es cero: no se puede facturar.'}
    iva_aviso = descripcion_iva_modificado(items)
    tals = elegir_talonarios(app, comp['tipo'])
    if not tals:
        return {'ok': False, 'error': f"No hay un talonario / punto de venta habilitado para {comp['tipo']}.\n\nRevisá la configuración de ARCA."}
    key = ''
    cli_fiscal: dict
    if cliente is not None:
        try:
            key = str(app._cli_key_for_record(cliente, ensure=True) or '').strip()
        except Exception:
            key = solo_digitos(cliente.get('cuit', ''))
        if not key:
            return {'ok': False, 'error': 'No se pudo obtener la clave interna del cliente.'}
        cli_fiscal = {
            'nombre': str(cliente.get('nombre', '') or ''),
            'cuit': str(cliente.get('cuit', '') or ''),
            'direccion': str(cliente.get('direccion', '') or ''),
            'localidad': str(cliente.get('localidad', '') or ''),
            'provincia': str(cliente.get('provincia', '') or ''),
            'cond_iva': str(comp['cond']),
            'email': str(cliente.get('email', '') or ''),
            'telefono': str(cliente.get('telefono', '') or ''),
        }
        if '_uid' in cliente:
            cli_fiscal['_uid'] = cliente['_uid']
    else:
        cli_fiscal = cliente_consumidor_final()
    plan = {
        'op_id': _nuevo_op_id(),
        'version': VERSION_PASO,
        'stage': 'NUEVO',
        'fecha': hoy_str(),
        'cliente': copy.deepcopy(cliente) if cliente is not None else None,
        'cli_key': key,
        'rec_key': key if cliente is not None else cuenta_consumidor_final(app)[0],
        'rec_cliente': copy.deepcopy(cliente) if cliente is not None else cuenta_consumidor_final(app)[1],
        'cli_fiscal': cli_fiscal,
        'comp': comp,
        'items': items,
        'tot': tot,
        'talonario': tals[0],
        'talonarios': tals,
        'pagos': [],
        'warnings': [],
        'iva_modificado': bool(iva_aviso),
        'iva_aviso': iva_aviso,
        # Clientes cargados: la factura SIEMPRE pasa por su Resumen de Cuenta
        # y los pagos se imputan con un recibo. Consumidor Final anónimo: contado.
        'cond_venta': 'Cuenta Corriente' if cliente is not None else 'Contado',
        'impactar_ctacte': cliente is not None,
        'impactar_caja': False,
    }
    return {'ok': True, 'plan': plan}


def aplicar_pagos_al_plan(plan: dict, pagos: list[dict]) -> str:
    """Fija los pagos elegidos y ajusta cómo impacta Caja. Devuelve error o ''."""
    anonimo = not plan.get('cli_key')
    err = validar_pagos(pagos, plan['tot']['total'], anonimo=anonimo)
    if err:
        return err
    plan['vuelto'] = _r2(sum(_r2(p.get('_vuelto', 0)) for p in pagos))
    plan['recibido_efectivo'] = _r2(sum(_r2(p.get('_recibido', 0)) for p in pagos))
    plan['pagos'] = [{k: v for k, v in p.items() if not str(k).startswith('_')} for p in copy.deepcopy(list(pagos))]
    # Caja la registra el RECIBO (solo efectivo); la factura nunca asienta Caja por su cuenta.
    plan['impactar_caja'] = False
    return ''


def texto_resumen_confirmacion(plan: dict, entorno: str = '') -> str:
    tot = plan['tot']
    pagado = _r2(sum(_r2(p['monto']) for p in plan.get('pagos', [])))
    cli = plan['cli_fiscal']['nombre']
    lineas = [
        f"Cliente: {cli}",
        f"Comprobante: {plan['comp']['tipo']}  ({plan['comp']['motivo']})",
        f"Punto de venta: {int((plan.get('talonario') or {}).get('pto_vta') or 0):04d}",
        f"Total: $ {fmt_money_es(tot['total'])}",
        f"Pagado: $ {fmt_money_es(pagado)}",
        f"Pendiente: $ {fmt_money_es(max(0.0, tot['total'] - pagado))}",
        f"Estado: {estado_pago(tot['total'], pagado)}",
    ]
    if _r2(plan.get('vuelto')) > 0:
        lineas.append(f"Recibido en efectivo: $ {fmt_money_es(plan['recibido_efectivo'])}   ->   VUELTO A DAR: $ {fmt_money_es(plan['vuelto'])}")
    if plan.get('iva_aviso'):
        lineas.insert(4, f"⚠ {plan['iva_aviso']}")
    if entorno:
        lineas.insert(0, f'ENTORNO ARCA: {entorno}')
    lineas.append('\nSe solicitará el CAE a ARCA. Una factura autorizada no se puede deshacer desde el programa.')
    return '\n'.join(lineas)


def texto_confirmacion_venta(plan: dict) -> str:
    tot = plan['tot']
    if not plan.get('cli_key'):
        plan['cli_fiscal'] = plan.get('cli_fiscal') or {'nombre': 'CONSUMIDOR FINAL'}
    pagado = _r2(sum(_r2(p['monto']) for p in plan.get('pagos', [])))
    lineas = [
        f"Cliente: {plan['cli_fiscal']['nombre']}",
        f"Total: $ {fmt_money_es(tot['total'])}",
        f"Pagado: $ {fmt_money_es(pagado)}",
        f"Pendiente: $ {fmt_money_es(max(0.0, tot['total'] - pagado))}",
    ]
    if plan.get('iva_aviso'):
        lineas.insert(1, f"⚠ {plan['iva_aviso']}")
    if _r2(plan.get('vuelto')) > 0:
        lineas.append(f"Recibido en efectivo: $ {fmt_money_es(plan['recibido_efectivo'])}   ->   VUELTO A DAR: $ {fmt_money_es(plan['vuelto'])}")
    return '\n'.join(lineas)


def totales_carrito(items: list[dict]) -> tuple[float, float, float]:
    """Subtotal, IVA y total del carrito (mismo cálculo por renglón que usa FINALIZAR VENTA)."""
    sub = iva = 0.0
    for it in items or []:
        q = float(it.get('qty', 1) or 1)
        u = float(it.get('unit', 0) or 0)
        pct = float(it.get('iva_pct', 0) or 0)
        net = round(q * u, 2)
        sub += net
        iva += round(net * pct / 100.0, 2)
    return round(sub, 2), round(iva, 2), round(sub + iva, 2)


def _carpeta_comprobantes_venta(app: Any, fecha: str) -> str:
    try:
        from gv_core_shared_files import build_shared_document_folder
        c = build_shared_document_folder(app, kind='pdf', tipo='VENTAS CONTADO', entidad='', fecha=fecha,
                                         usar_entidad=False, usar_fecha=True)
        if c:
            return c
    except Exception:
        pass
    c = os.path.join(BASE_DIR, 'COMPROBANTES_VENTAS')
    os.makedirs(c, exist_ok=True)
    return c


def generar_comprobante_venta(app: Any, plan: dict, items: list[dict], venta_ref: str) -> str:
    """PDF simple de una venta de contado sin cliente (NO es una factura)."""
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    fecha = plan.get('fecha') or hoy_str()
    ruta = os.path.join(_carpeta_comprobantes_venta(app, fecha), f'Comprobante_{venta_ref}.pdf')
    doc = SimpleDocTemplate(ruta, pagesize=(595.27, 841.89), leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=15 * mm, bottomMargin=15 * mm)
    styles = getSampleStyleSheet()
    story: list[Any] = []
    try:
        story.append(app._pdf_header(styles))
    except Exception:
        try:
            snap = app._fac_emisor_snapshot()
            story.append(Paragraph(f"<b>{snap.get('nombre', '')}</b>", styles['Title']))
        except Exception:
            pass
    story += [Spacer(1, 8), Paragraph('<b>COMPROBANTE DE VENTA</b>', styles['Title']),
              Paragraph('Documento no válido como factura', styles['Normal']), Spacer(1, 6),
              Paragraph(f'N°: {venta_ref} &nbsp;&nbsp;&nbsp; Fecha: {fecha} &nbsp;&nbsp;&nbsp; Cliente: CONSUMIDOR FINAL', styles['Normal']),
              Spacer(1, 8)]
    filas = [['Código', 'Descripción', 'Cant.', 'P. unit.', 'IVA %', 'Importe']]
    for it in items:
        q = float(it.get('qty', 1) or 1)
        u = float(it.get('unit', 0) or 0)
        pct = float(it.get('iva_pct', 0) or 0)
        neto = round(q * u, 2)
        bruto = round(neto + round(neto * pct / 100.0, 2), 2)
        filas.append([str(it.get('codigo', '') or ''), Paragraph(str(it.get('desc', '') or ''), styles['Normal']),
                      f'{q:g}', fmt_money_es(u), f'{pct:g}', fmt_money_es(bruto)])
    t = Table(filas, colWidths=[24 * mm, 70 * mm, 16 * mm, 24 * mm, 14 * mm, 26 * mm], repeatRows=1)
    t.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#e5e7eb')), ('GRID', (0, 0), (-1, -1), 0.4, colors.grey),
                           ('FONTSIZE', (0, 0), (-1, -1), 8.5), ('ALIGN', (2, 1), (-1, -1), 'RIGHT'),
                           ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')]))
    story += [t, Spacer(1, 8)]
    tot = plan['tot']
    story.append(Paragraph(f"Subtotal: $ {fmt_money_es(tot['neto'])} &nbsp;&nbsp; IVA: $ {fmt_money_es(tot['iva'])}", styles['Normal']))
    story.append(Paragraph(f"<b>TOTAL: $ {fmt_money_es(tot['total'])}</b>", styles['Heading2']))
    story.append(Paragraph('<b>Forma de pago</b>', styles['Normal']))
    for p in plan.get('pagos', []):
        story.append(Paragraph(f"{p.get('detalle') or p.get('forma_pago')}: $ {fmt_money_es(p['monto'])}", styles['Normal']))
    if plan.get('recibo_numero'):
        story.append(Paragraph(f"Recibo N°: {plan['recibo_numero']}", styles['Normal']))
    if _r2(plan.get('vuelto')) > 0:
        story.append(Paragraph(f"Recibido en efectivo: $ {fmt_money_es(plan['recibido_efectivo'])} &nbsp;&nbsp; Vuelto: $ {fmt_money_es(plan['vuelto'])}", styles['Normal']))
    doc.build(story)
    return ruta


def registrar_venta_contado(app: Any, plan: dict, items: list[dict]) -> dict:
    """Venta de contado sin cliente: RECIBO normal + comprobante simple de la venta.

    El recibo se registra en la cuenta CONSUMIDOR FINAL con el mismo servicio que usan los clientes
    (numeración, PDF en RECIBOS, Caja solo por el efectivo, cheques a CHEQUES.xlsx). No se crea ningún
    cliente. Repetir la llamada con el mismo plan no duplica nada.
    """
    previo = plan.get('_venta_contado_out')
    if previo:
        return previo
    key, cli = cuenta_consumidor_final(app)
    base = registrar_venta(app, plan, cli, key, items)
    venta_ref = base['venta_ref']
    plan['venta_ref'] = venta_ref
    plan.setdefault('fecha', hoy_str())
    warnings = list(base.get('warnings') or [])
    recibo = base.get('recibo')
    plan['recibo_numero'] = (recibo or {}).get('numero')
    ruta = ''
    try:
        ruta = generar_comprobante_venta(app, plan, items, venta_ref)
    except Exception as exc:
        warnings.append(f'La venta y el recibo se registraron pero falló el PDF del comprobante: {exc}')
    _log('Venta de contado sin cliente registrada', detalle=f'{venta_ref} total={plan["tot"]["total"]} recibo={plan["recibo_numero"]}')
    out = {'venta_ref': venta_ref, 'warnings': warnings, 'recibo': recibo, 'comprobante': ruta, 'rec_key': key}
    if ruta:      # el historial reimprime el comprobante desde acá
        try:
            for it in app._res_get_obj(key).get('items', []):
                if it.get('venta_ref') == venta_ref:
                    it['comprobante_pdf'] = ruta
            app._save_resumenes()
        except Exception as exc:
            warnings.append(f'No se pudo anotar el comprobante en el historial: {exc}')
    plan['_venta_contado_out'] = out
    return out


def registrar_venta(app: Any, plan: dict, cli: dict, key: str, items: list[dict]) -> dict:
    """Registra la venta en el Resumen de Cuenta y, si hay pagos, el recibo.

    Mismo registro que hacía FINALIZAR VENTA (paso 46): un ítem por artículo y un recibo imputado.
    """
    obj = app._res_get_obj(key)
    obj.setdefault('items', [])
    next_id = int(app.resumenes.setdefault('_meta', {}).setdefault('next_item_id', 1) or 1)
    venta_ref = f"VENTA-{datetime.now().strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:4]}"   # única aunque haya dos en el mismo segundo
    applied = []
    for it in items:
        q = float(it.get('qty', 1) or 1)
        unit = float(it.get('unit', 0) or 0)
        pct = float(it.get('iva_pct', 0) or 0)
        net = round(q * unit, 2)
        obj['items'].append({
            'id': next_id,
            'orden': f"{venta_ref} | {str(it.get('codigo', '') or '')} {str(it.get('desc', '') or '')}".strip(),
            'factura': '', 'fecha': hoy_str(), 'monto': net, 'iva_pct': pct, 'paid': False, 'stmt_num': None,
            'origen': 'VENTAS', 'venta_ref': venta_ref,
            'codigo': str(it.get('codigo', '') or ''), 'desc': str(it.get('desc', '') or ''), 'qty': q, 'unit': unit,
            'iva_modificado': abs(pct - float(it.get('iva_pct_lista', pct) or 0)) > 1e-9,
        })
        applied.append({'item_id': next_id, 'tipo': 'ORDEN/REMITO', 'numero': venta_ref})
        next_id += 1
    app.resumenes['_meta']['next_item_id'] = next_id
    app._save_resumenes()
    out: dict[str, Any] = {'venta_ref': venta_ref, 'warnings': [], 'recibo': None}
    if plan.get('pagos'):
        pagos = copy.deepcopy(list(plan['pagos']))
        res = _svc.svc_recibo_guardar(app, sel_norm=key, cliente=cli, pagos_actuales=pagos, fecha=hoy_str(),
                                      observaciones=f'Cobro de {venta_ref}', aplicado_a=applied)
        out['warnings'] = list(res.get('warnings') or [])
        rc = res.get('recibo') or {}
        out['recibo'] = {'numero': rc.get('numero'), 'ruta_pdf': res.get('ruta_pdf', '')}
    return out


# ----------------------------------------------------------------------------
# Interfaz: pestaña Ventas, ventana de cobro y orquestación en segundo plano
# ----------------------------------------------------------------------------
def _fit_font(label: Any, text: str, max_px: int, base: int, minimo: int = 14) -> None:
    """Reduce la tipografía de un label para que importes grandes no se corten."""
    try:
        size = base
        while size > minimo:
            f = tkfont.Font(family='Segoe UI', size=size, weight='bold')
            if f.measure(text) <= max_px:
                break
            size -= 2
        label.configure(font=('Segoe UI', size, 'bold'))
    except Exception:
        pass


def _info_cliente_texto(self: Any) -> tuple[str, str]:
    """(texto, color) para la línea de estado del buscador de clientes."""
    nombre = ''
    try:
        nombre = str(self.ventas_cliente_var.get() or '').strip()
    except Exception:
        pass
    if not nombre:
        return ('Sin cliente seleccionado  ->  se factura a CONSUMIDOR FINAL (Factura B)', '#475569')
    cli = buscar_cliente_exacto(self, nombre)
    if cli is None:
        return ('⚠  El texto no coincide con ningún cliente: elegilo de la lista desplegable', '#b45309')
    comp = resolver_comprobante(cli)
    cuit = str(cli.get('cuit', '') or '').strip() or 'sin CUIT'
    if not comp['ok']:
        return (f"✔ {cli.get('nombre', '')}  |  {cuit}  |  ⚠ {comp['error'].splitlines()[0]}", '#b45309')
    return (f"✔ {cli.get('nombre', '')}  |  CUIT {cuit}  |  {comp['cond']}  ->  {comp['tipo']}", '#166534')


def _actualizar_info_cliente(self: Any, *_: Any) -> None:
    try:
        texto, color = _info_cliente_texto(self)
        self.ventas_cliente_info_var.set(texto)
        self.ventas_cliente_info_lbl.configure(fg=color)
        nom = str(self.ventas_cliente_var.get() or '').strip()
        self.ventas_cliente_nombre_var.set(nom if nom else 'CONSUMIDOR FINAL')
    except Exception:
        pass


def _crear_tab_ventas(self: Any) -> None:
    """Pestaña Ventas (PASO 50): buscador propio, importes grandes y botón FACTURAR."""
    if hasattr(self, 'ventas_frame'):
        try:
            self.notebook.forget(self.ventas_frame)
            self.ventas_frame.destroy()
        except Exception:
            pass
    self.ventas_items = list(getattr(self, 'ventas_items', []) or [])
    self._gv47_selected_index = None
    bg = '#f2f4f7'
    frame = tk.Frame(self.notebook, bg=bg)
    self.ventas_frame = frame
    self.notebook.add(frame, text='Ventas')
    # Dentro de Ventas: "Nueva venta" (lo de siempre) e "Historial de ventas".
    sub = ttk.Notebook(frame)
    sub.pack(fill='both', expand=True)
    nueva = tk.Frame(sub, bg=bg)
    hist = tk.Frame(sub, bg='#f2f4f7')
    sub.add(nueva, text='   Nueva venta   ')
    sub.add(hist, text='   Historial de ventas   ')
    self.ventas_subnotebook = sub
    try:
        import gv_core_ventas_historial as _hist
        _hist.crear_panel_historial(self, hist, sub)
    except Exception as exc:      # el historial nunca puede impedir vender
        tk.Label(hist, text=f'El historial de ventas no está disponible: {exc}', bg='#f2f4f7', fg='#b91c1c').pack(pady=30)

    # ---- Fila superior: BUSCADOR (panel propio) | CLIENTE DE LA VENTA (panel aparte) ----
    top = tk.Frame(nueva, bg=bg)
    top.pack(fill='x', padx=12, pady=(10, 4))
    top.grid_columnconfigure(0, weight=3)
    top.grid_columnconfigure(1, weight=2, minsize=360)
    self.ventas_cliente_var = tk.StringVar(value='')
    self.ventas_cliente_combo = None   # el campo editable fue reemplazado por buscador + panel de cliente
    self._gv48_clientes_por_nombre = {
        str(c.get('nombre', '') or '').strip(): c
        for c in (getattr(self, 'clientes', []) or [])
        if isinstance(c, dict) and str(c.get('nombre', '') or '').strip()
    }

    buscador = tk.LabelFrame(top, text='  🔍  BUSCADOR DE CLIENTES  ', bg='#ffffff', fg='#0b3d91',
                             font=('Segoe UI', 11, 'bold'), padx=10, pady=6, bd=2, relief='groove', labelanchor='nw')
    buscador.grid(row=0, column=0, sticky='nsew', padx=(0, 12))
    fila = tk.Frame(buscador, bg='#ffffff')
    fila.pack(fill='x')
    tk.Label(fila, text='Buscar:', bg='#ffffff', font=('Segoe UI', 11, 'bold')).pack(side='left')
    self._gv51_busqueda_var = tk.StringVar(value='')
    ent = tk.Entry(fila, textvariable=self._gv51_busqueda_var, font=('Segoe UI', 13), relief='solid', bd=1)
    ent.pack(side='left', fill='x', expand=True, padx=(8, 0), ipady=4)
    self._gv51_busqueda_entry = ent
    lf = tk.Frame(buscador, bg='#ffffff')
    lf.pack(fill='both', expand=True, pady=(6, 0))
    lb = tk.Listbox(lf, height=4, font=('Segoe UI', 11), activestyle='dotbox', exportselection=False)
    sbl = ttk.Scrollbar(lf, orient='vertical', command=lb.yview)
    lb.configure(yscrollcommand=sbl.set)
    lb.pack(side='left', fill='both', expand=True)
    sbl.pack(side='right', fill='y')
    self._gv51_lista = lb
    self._gv51_resultados = []
    tk.Label(buscador, text='Escribí nombre, CUIT o teléfono y elegí con doble clic o Enter. Vacío = Consumidor Final.',
             bg='#ffffff', fg='#64748b', font=('Segoe UI', 9), anchor='w').pack(fill='x', pady=(4, 0))

    elegido = tk.LabelFrame(top, text='  👤  CLIENTE DE LA VENTA  ', bg='#ffffff', fg='#166534',
                            font=('Segoe UI', 11, 'bold'), padx=12, pady=8, bd=2, relief='groove', labelanchor='nw')
    elegido.grid(row=0, column=1, sticky='nsew')
    self.ventas_cliente_nombre_var = tk.StringVar(value='CONSUMIDOR FINAL')
    tk.Label(elegido, textvariable=self.ventas_cliente_nombre_var, bg='#ffffff', fg='#101828',
             font=('Segoe UI', 15, 'bold'), anchor='w', wraplength=340, justify='left').pack(fill='x')
    self.ventas_cliente_info_var = tk.StringVar(value='')
    self.ventas_cliente_info_lbl = tk.Label(elegido, textvariable=self.ventas_cliente_info_var, bg='#ffffff',
                                            fg='#475569', font=('Segoe UI', 10, 'bold'), anchor='w',
                                            wraplength=340, justify='left')
    self.ventas_cliente_info_lbl.pack(fill='x', pady=(4, 6))
    tk.Button(elegido, text='✖ Quitar cliente', command=lambda: self.ventas_cliente_var.set(''),
              font=('Segoe UI', 9, 'bold'), padx=8, pady=3).pack(anchor='w')

    def _filtrar_lista(*_: Any) -> None:
        q = str(self._gv51_busqueda_var.get() or '').strip().casefold()
        qd = solo_digitos(q)
        res = []
        for c in (getattr(self, 'clientes', []) or []):
            if not isinstance(c, dict):
                continue
            nom = str(c.get('nombre', '') or '').strip()
            if not nom:
                continue
            campos = [nom.casefold(), str(c.get('razon_social', '') or '').casefold(), str(c.get('telefono', '') or '').casefold(), str(c.get('cuit', '') or '').casefold()]
            if not q or any(q in x for x in campos) or (qd and qd in solo_digitos(c.get('cuit', ''))):
                res.append(nom)
        res.sort(key=str.casefold)
        self._gv51_resultados = res[:300]
        try:
            lb.delete(0, 'end')
            for nom in self._gv51_resultados:
                lb.insert('end', nom)
        except Exception:
            pass

    def _elegir(*_: Any) -> None:
        try:
            sel = lb.curselection()
            idx = int(sel[0]) if sel else 0
            nom = self._gv51_resultados[idx]
        except Exception:
            return
        self.ventas_cliente_var.set(nom)
        self._gv51_busqueda_var.set('')

    self._gv51_filtrar_lista = _filtrar_lista
    self._gv51_busqueda_var.trace_add('write', _filtrar_lista)
    lb.bind('<Double-Button-1>', _elegir)
    lb.bind('<Return>', _elegir)
    ent.bind('<Return>', lambda e: (lb.selection_set(0), _elegir()) if self._gv51_resultados else None)
    ent.bind('<Down>', lambda e: (lb.focus_set(), lb.selection_set(0)))
    ent.bind('<FocusIn>', _filtrar_lista)
    self.ventas_cliente_var.trace_add('write', lambda *_: _actualizar_info_cliente(self))
    _filtrar_lista()

    # ---- Acciones sobre artículos ----
    acciones = tk.Frame(nueva, bg=bg)
    acciones.pack(fill='x', padx=12, pady=(4, 2))
    for text, cmd in [('Modificar cantidad', self._gv_ventas_modificar), ('Modificar IVA', lambda: _modificar_iva_item(self)),
                      ('Quitar artículo', self._gv_ventas_quitar), ('Limpiar venta', self._gv_ventas_vaciar)]:
        tk.Button(acciones, text=text, command=cmd, font=('Segoe UI', 9, 'bold'), padx=8, pady=4).pack(side='left', padx=(0, 6))

    # ---- Cuerpo: artículos a la izquierda, resumen grande a la derecha ----
    body = tk.Frame(nueva, bg=bg)
    body.pack(fill='both', expand=True, padx=12, pady=4)
    body.grid_columnconfigure(0, weight=1)
    body.grid_columnconfigure(1, weight=0, minsize=430)
    body.grid_rowconfigure(0, weight=1)

    left = tk.LabelFrame(body, text=' Artículos de la venta ', bg='white', padx=8, pady=7,
                         font=('Segoe UI', 10, 'bold'), labelanchor='nw')
    left.grid(row=0, column=0, sticky='nsew', padx=(0, 10))
    canvas = tk.Canvas(left, bg='white', highlightthickness=0, borderwidth=0)
    sb = ttk.Scrollbar(left, orient='vertical', command=canvas.yview)
    inner = tk.Frame(canvas, bg='white')
    inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.create_window((0, 0), window=inner, anchor='nw', tags=('inner',))
    canvas.configure(yscrollcommand=sb.set)
    canvas.pack(side='left', fill='both', expand=True)
    sb.pack(side='right', fill='y')
    canvas.bind('<Configure>', lambda e: canvas.itemconfigure('inner', width=e.width))
    self._gv47_items_inner = inner
    self._gv47_items_canvas = canvas
    self._gv47_cards = []

    right = tk.LabelFrame(body, text=' RESUMEN DE VENTA ', bg='#eaf0f8', fg='#172b4d', padx=16, pady=12,
                          font=('Segoe UI', 12, 'bold'), labelanchor='nw', bd=2, relief='groove')
    right.grid(row=0, column=1, sticky='nsew')
    self.ventas_totales_var = tk.StringVar(value='Subtotal: $ 0,00     IVA: $ 0,00     TOTAL: $ 0,00')
    self.ventas_sub_var = tk.StringVar(value='$ 0,00')
    self.ventas_iva_var = tk.StringVar(value='$ 0,00')
    self.ventas_total_var = tk.StringVar(value='$ 0,00')
    self._gv50_big_labels = []
    iva_box = tk.Frame(right, bg='#eaf0f8')
    iva_box.pack(fill='x', pady=(0, 4))
    tk.Label(iva_box, text='IVA DE LA VENTA', bg='#eaf0f8', fg='#172b4d', font=('Segoe UI', 11, 'bold')).pack(side='left')
    self.ventas_iva_modo_var = tk.StringVar(value=IVA_SEGUN_LISTA)
    cb_iva = ttk.Combobox(iva_box, textvariable=self.ventas_iva_modo_var, values=list(OPCIONES_IVA), state='readonly',
                          width=12, font=('Segoe UI', 11))
    cb_iva.pack(side='right')
    cb_iva.bind('<<ComboboxSelected>>', lambda e: _on_modo_iva(self))
    self.ventas_iva_aviso_var = tk.StringVar(value='')
    tk.Label(right, textvariable=self.ventas_iva_aviso_var, bg='#eaf0f8', fg='#b91c1c', font=('Segoe UI', 10, 'bold'),
             wraplength=380, justify='left', anchor='w').pack(fill='x')
    for label, var, base in [('SUBTOTAL', self.ventas_sub_var, 34), ('IVA', self.ventas_iva_var, 34)]:
        tk.Label(right, text=label, bg='#eaf0f8', fg='#172b4d', font=('Segoe UI', 15, 'bold')).pack(anchor='w', pady=(8, 0))
        lbl = tk.Label(right, textvariable=var, bg='#eaf0f8', fg='#101828', font=('Segoe UI', base, 'bold'), anchor='e')
        lbl.pack(fill='x', pady=(0, 4))
        self._gv50_big_labels.append((lbl, var, base))
    tk.Frame(right, bg='#9aaec8', height=2).pack(fill='x', pady=(8, 8))
    total_box = tk.Frame(right, bg='#d9f2e3', bd=3, relief='solid', highlightthickness=2, highlightbackground='#2f855a')
    total_box.pack(fill='x', pady=(2, 10))
    tk.Label(total_box, text='TOTAL A PAGAR', bg='#d9f2e3', fg='#14532d', font=('Segoe UI', 16, 'bold')).pack(anchor='w', padx=10, pady=(8, 0))
    lbl_total = tk.Label(total_box, textvariable=self.ventas_total_var, bg='#d9f2e3', fg='#064e3b',
                         font=('Segoe UI', 46, 'bold'), anchor='e')
    lbl_total.pack(fill='x', padx=10, pady=(0, 8))
    self._gv50_big_labels.append((lbl_total, self.ventas_total_var, 46))

    tk.Button(right, text='GENERAR REMITO', command=self._gv_ventas_generar_remito,
              font=('Segoe UI', 10, 'bold'), padx=10, pady=8).pack(fill='x', pady=4)
    tk.Button(right, text='FINALIZAR VENTA', command=self._gv_ventas_finalizar,
              font=('Segoe UI', 11, 'bold'), padx=10, pady=10).pack(fill='x', pady=4)
    # FACTURAR: debajo de FINALIZAR VENTA. Emite directamente (sin pasar por Facturación).
    self._gv49_facturar_btn = tk.Button(right, text='FACTURAR', command=self._gv50_facturar,
                                        font=('Segoe UI', 12, 'bold'), padx=10, pady=12, bg='#1d4ed8', fg='white',
                                        activebackground='#1e40af', activeforeground='white')
    self._gv49_facturar_btn.pack(fill='x', pady=4)
    right.bind('<Configure>', lambda e: _ajustar_fuentes(self))
    self._gv_ventas_refresh()
    _actualizar_info_cliente(self)


def _ajustar_fuentes(self: Any) -> None:
    try:
        ancho = max(200, int(self._gv50_big_labels[0][0].winfo_width() or 0) - 12)
    except Exception:
        ancho = 360
    if ancho < 150:
        ancho = 360
    for lbl, var, base in getattr(self, '_gv50_big_labels', []):
        try:
            _fit_font(lbl, str(var.get()), ancho, base)
        except Exception:
            pass


def _normalizar_iva_en_app(self: Any) -> None:
    items = getattr(self, 'ventas_items', None)
    var = getattr(self, 'ventas_iva_modo_var', None)
    if items is None or var is None:
        return
    if not items:
        if var.get() != IVA_SEGUN_LISTA:
            var.set(IVA_SEGUN_LISTA)      # carrito vacío: la próxima venta arranca con el IVA de la lista
        return
    normalizar_iva_carrito(items, var.get())


def _actualizar_aviso_iva(self: Any) -> None:
    try:
        self.ventas_iva_aviso_var.set(('⚠ ' + descripcion_iva_modificado(getattr(self, 'ventas_items', []) or []))
                                      if hay_iva_modificado(getattr(self, 'ventas_items', []) or []) else '')
    except Exception:
        pass


def _on_modo_iva(self: Any) -> None:
    items = getattr(self, 'ventas_items', []) or []
    if not items:
        self.ventas_iva_modo_var.set(IVA_SEGUN_LISTA)
        messagebox.showinfo('Ventas', 'Primero agregá artículos a la venta.', parent=self)
        return
    aplicar_iva_venta(items, self.ventas_iva_modo_var.get())
    self._gv_ventas_refresh()


def _modificar_iva_item(self: Any) -> None:
    items = getattr(self, 'ventas_items', []) or []
    idx = getattr(self, '_gv47_selected_index', None)
    if idx is None or idx < 0 or idx >= len(items):
        messagebox.showinfo('Ventas', 'Seleccioná primero un artículo de la lista.', parent=self)
        return
    it = items[idx]
    _registrar_lista(it)
    win = tk.Toplevel(self)
    win.title('Modificar IVA del artículo')
    win.transient(self)
    win.grab_set()
    box = ttk.Frame(win, padding=14)
    box.pack(fill='both', expand=True)
    ttk.Label(box, text=str(it.get('desc', '') or it.get('codigo', '') or 'Artículo'), font=('Segoe UI', 10, 'bold'),
              wraplength=360).pack(anchor='w')
    ttk.Label(box, text=f"IVA de la lista: {texto_pct(it['iva_pct_lista'])}      IVA actual: {texto_pct(it['iva_pct'])}").pack(anchor='w', pady=(4, 8))
    volver = f"Volver al de la lista ({texto_pct(it['iva_pct_lista'])})"
    var = tk.StringVar(value=texto_pct(it['iva_pct']))
    ttk.Combobox(box, textvariable=var, values=list(OPCIONES_IVA[1:]) + [volver], state='readonly', width=30).pack(anchor='w')
    ttk.Label(box, text='El precio sin IVA no cambia: cambian el IVA y el total del artículo.', foreground='#475569').pack(anchor='w', pady=(8, 10))

    def aceptar() -> None:
        txt = var.get()
        cambiar_iva_item(it, None if txt == volver else pct_desde_texto(txt))
        win.destroy()
        self._gv_ventas_refresh()

    fila = ttk.Frame(box)
    fila.pack(fill='x')
    ttk.Button(fila, text='Cancelar', command=win.destroy).pack(side='right')
    ttk.Button(fila, text='Aceptar', command=aceptar).pack(side='right', padx=8)
    _centrar_ventana(win)


def _refrescar_ventas(self: Any) -> None:
    original = getattr(type(self), '_gv50_refresh_original', None)
    try:
        _normalizar_iva_en_app(self)
    except Exception:
        pass
    if callable(original):
        original(self)
    _actualizar_aviso_iva(self)
    try:
        _ajustar_fuentes(self)
    except Exception:
        pass


# ---------------------------- ventana de cobro -------------------------------
def _centrar_ventana(win: Any) -> None:
    """Ajusta la ventana a su contenido (sin scroll) y la centra en la pantalla."""
    try:
        win.update_idletasks()
        sw, sh = int(win.winfo_screenwidth()), int(win.winfo_screenheight())
        w = min(max(int(win.winfo_reqwidth()), 700), sw - 40)
        h = min(int(win.winfo_reqheight()) + 10, sh - 90)
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2 - 20)
        win.geometry(f'{w}x{h}+{x}+{y}')
    except Exception:
        pass


def _dialogo_cobro(self: Any, plan: dict, on_confirm, modo: str = 'factura') -> None:
    """Ventana modal de cobro. modo 'factura' (FACTURAR) o 'venta' (FINALIZAR VENTA)."""
    es_venta = (modo == 'venta')
    total = float(plan['tot']['total'])
    anonimo = not plan.get('cli_key')
    win = tk.Toplevel(self)
    win.title('FINALIZAR VENTA - Medios de pago' if es_venta else 'FACTURAR - Cobro y emisión')
    win.transient(self)
    win.grab_set()
    box = ttk.Frame(win, padding=8)
    box.pack(fill='both', expand=True)
    box.columnconfigure(0, weight=1)

    cab = tk.Frame(box)
    cab.grid(row=0, column=0, sticky='ew')
    tk.Label(cab, text=f"Cliente: {plan['cli_fiscal']['nombre']}", font=('Segoe UI', 12, 'bold')).pack(anchor='w')
    if es_venta and anonimo:
        tk.Label(cab, text='Venta de contado sin cliente: se cobra el total y se imprime un comprobante simple (no es una factura).',
                 font=('Segoe UI', 10, 'bold'), fg='#1d4ed8').pack(anchor='w')
    elif es_venta:
        tk.Label(cab, text='La venta se registra en el Resumen de Cuenta del cliente (sin emitir factura).',
                 font=('Segoe UI', 10, 'bold'), fg='#1d4ed8').pack(anchor='w')
    else:
        tk.Label(cab, text=f"Comprobante a emitir: {plan['comp']['tipo']}   ({plan['comp']['motivo']})",
                 font=('Segoe UI', 11, 'bold'), fg='#1d4ed8').pack(anchor='w')
    if not es_venta and plan['comp'].get('leyenda'):
        tk.Label(cab, text=f"Leyenda ARCA: «{plan['comp']['leyenda']}»", font=('Segoe UI', 9), fg='#475569').pack(anchor='w')
    tals = list(plan.get('talonarios') or [])
    tal_var = tk.StringVar(value='')
    if len(tals) > 1:
        fila = tk.Frame(cab)
        fila.pack(anchor='w', pady=(4, 0))
        tk.Label(fila, text='Talonario:', font=('Segoe UI', 10, 'bold')).pack(side='left')
        etiquetas = []
        for t in tals:
            etiquetas.append(f"{t.get('nombre', '')} | PV {int(t.get('pto_vta', 0)):04d}")
        tal_var.set(etiquetas[0])
        ttk.Combobox(fila, textvariable=tal_var, values=etiquetas, state='readonly', width=40).pack(side='left', padx=6)
    else:
        etiquetas = []

    tots = tk.Frame(box)
    tots.grid(row=1, column=0, sticky='ew', pady=(8, 4))
    tk.Label(tots, text=f"SUBTOTAL: $ {fmt_money_es(plan['tot']['neto'])}", font=('Segoe UI', 14, 'bold')).pack(side='left', padx=(0, 22))
    tk.Label(tots, text=f"IVA: $ {fmt_money_es(plan['tot']['iva'])}", font=('Segoe UI', 14, 'bold')).pack(side='left', padx=(0, 22))
    tk.Label(tots, text=f"TOTAL: $ {fmt_money_es(total)}", font=('Segoe UI', 20, 'bold'), fg='#064e3b').pack(side='left')

    pagos: list[dict] = []
    resumen = tk.StringVar()
    estado_var = tk.StringVar()
    estado_lbl = tk.Label(box, textvariable=estado_var, font=('Segoe UI', 12, 'bold'))
    pagado_lbl = tk.Label(box, textvariable=resumen, font=('Segoe UI', 11, 'bold'))

    atajos = ttk.LabelFrame(box, text='Forma de cobro', padding=4)
    atajos.grid(row=2, column=0, sticky='ew', pady=3)
    form = ttk.LabelFrame(box, text='Agregar pago (se pueden combinar varios medios)', padding=4)
    form.grid(row=3, column=0, sticky='ew', pady=3)
    forma = tk.StringVar(value='Efectivo')
    monto = tk.StringVar()
    numero = tk.StringVar()
    banco = tk.StringVar()
    emision = tk.StringVar(value=hoy_str())
    vto = tk.StringVar()
    obs = tk.StringVar()
    ttk.Label(form, text='Medio').grid(row=0, column=0, sticky='w')
    ttk.Combobox(form, textvariable=forma, values=list(MEDIOS_PAGO), state='readonly', width=15).grid(row=1, column=0, padx=3)
    ttk.Label(form, text='Importe').grid(row=0, column=1, sticky='w')
    ent_monto = ttk.Entry(form, textvariable=monto, width=16)
    ent_monto.grid(row=1, column=1, padx=3)
    ttk.Label(form, text='N° cheque').grid(row=0, column=2, sticky='w')
    e_num = ttk.Entry(form, textvariable=numero, width=14)
    e_num.grid(row=1, column=2, padx=3)
    ttk.Label(form, text='Banco').grid(row=0, column=3, sticky='w')
    e_banco = ttk.Entry(form, textvariable=banco, width=16)
    e_banco.grid(row=1, column=3, padx=3)
    ttk.Label(form, text='Emisión').grid(row=0, column=4, sticky='w')
    e_em = ttk.Entry(form, textvariable=emision, width=12)
    e_em.grid(row=1, column=4, padx=3)
    ttk.Label(form, text='Vencimiento').grid(row=0, column=5, sticky='w')
    e_vto = ttk.Entry(form, textvariable=vto, width=12)
    e_vto.grid(row=1, column=5, padx=3)
    ttk.Label(form, text='Observación').grid(row=2, column=0, sticky='w', pady=(5, 0))
    ttk.Entry(form, textvariable=obs, width=46).grid(row=3, column=0, columnspan=3, sticky='ew', padx=3)

    tree = ttk.Treeview(box, columns=('forma', 'monto', 'detalle'), show='headings', height=3)
    for c, t, w in [('forma', 'MEDIO', 110), ('monto', 'IMPORTE', 120), ('detalle', 'DATOS', 440)]:
        tree.heading(c, text=t)
        tree.column(c, width=w, anchor='e' if c == 'monto' else 'w')
    tree.grid(row=4, column=0, sticky='nsew', pady=4)
    pagado_lbl.grid(row=5, column=0, sticky='e')
    vuelto_var = tk.StringVar(value='')
    vuelto_lbl = tk.Label(box, textvariable=vuelto_var, font=('Segoe UI', 16, 'bold'), fg='#b91c1c')
    vuelto_lbl.grid(row=6, column=0, sticky='e')
    estado_lbl.grid(row=7, column=0, sticky='e', pady=(0, 2))

    def pagado() -> float:
        return _r2(sum(_r2(p['monto']) for p in pagos))

    def vuelto_total() -> float:
        return _r2(sum(_r2(p.get('_vuelto', 0)) for p in pagos))

    def refrescar() -> None:
        p = pagado()
        resumen.set(f"Paga ahora: $ {fmt_money_es(p)}     |     Queda pendiente: $ {fmt_money_es(max(0.0, total - p))}")
        est = estado_pago(total, p)
        txt = {ESTADO_PENDIENTE: 'FACTURA PENDIENTE (sin pago)', ESTADO_PARCIAL: 'FACTURA PARCIALMENTE PAGADA',
               ESTADO_CANCELADA: 'FACTURA CANCELADA (pago total)'}[est]
        color = {ESTADO_PENDIENTE: '#b45309', ESTADO_PARCIAL: '#1d4ed8', ESTADO_CANCELADA: '#166534'}[est]
        estado_var.set(txt)
        estado_lbl.configure(fg=color)
        pend = max(0.0, total - p)
        monto.set(fmt_money_es(pend) if pend > 0.004 else '')
        v = vuelto_total()
        vuelto_var.set(f'VUELTO A DAR: $ {fmt_money_es(v)}' if v > 0.004 else '')

    def upd_campos(*_: Any) -> None:
        cheque = forma.get() in ('Cheque', 'ECHEQ')
        for w in (e_num, e_banco, e_em, e_vto):
            w.configure(state='normal' if cheque else 'disabled')

    forma.trace_add('write', upd_campos)
    upd_campos()

    def agregar() -> None:
        try:
            m = _r2(safe_float(monto.get()))
        except Exception:
            m = 0.0
        if m <= 0:
            messagebox.showwarning('Cobro', 'Ingresá un importe válido.', parent=win)
            return
        f = forma.get()
        pendiente = _r2(total - pagado())
        if pendiente <= 0.004:
            messagebox.showinfo('Cobro', 'La factura ya está cubierta por los pagos cargados.', parent=win)
            return
        recibido = m
        vuelto = 0.0
        if _r2(pagado() + m) > total + 0.01:
            if f != 'Efectivo':
                messagebox.showwarning('Cobro', 'Sólo el pago en Efectivo puede superar el total (se da vuelto). '
                                       'Transferencias y cheques deben ser por el importe a pagar.', parent=win)
                return
            vuelto = _r2(m - pendiente)
            m = pendiente
        row = {'fecha': hoy_str(), 'forma_pago': f, 'monto': m, 'detalle': f}
        if vuelto > 0:
            row['_vuelto'] = vuelto
            row['_recibido'] = recibido
            row['detalle'] = f'Efectivo (recibido $ {fmt_money_es(recibido)} - vuelto $ {fmt_money_es(vuelto)})'
        if f in ('Cheque', 'ECHEQ'):
            n, b, em, vv = numero.get().strip(), banco.get().strip(), emision.get().strip(), vto.get().strip()
            if not n or not b:
                messagebox.showwarning('Cheque', 'Completá número y banco.', parent=win)
                return
            from gv_core_utils import parse_fecha_ddmmyyyy
            if em and not parse_fecha_ddmmyyyy(em):
                messagebox.showwarning('Cheque', 'Fecha de emisión inválida (DD/MM/AAAA).', parent=win)
                return
            if vv and not parse_fecha_ddmmyyyy(vv):
                messagebox.showwarning('Cheque', 'Fecha de vencimiento inválida (DD/MM/AAAA).', parent=win)
                return
            row.update({'cheque_numero': n, 'cheque_banco': b, 'cheque_emision': em, 'cheque_vencimiento': vv,
                        'detalle': f'{f} {n} - {b} - Vto {vv}'})
        if obs.get().strip():
            row['detalle'] += ' | ' + obs.get().strip()
        pagos.append(row)
        tree.insert('', 'end', values=(f, fmt_money_es(m), row['detalle']))
        numero.set('')
        banco.set('')
        vto.set('')
        obs.set('')
        refrescar()
        if vuelto > 0:
            messagebox.showinfo('VUELTO', f"Total a pagar: $ {fmt_money_es(total)}\n"
                                f"Recibido: $ {fmt_money_es(recibido)}\n\n"
                                f"VUELTO A DAR: $ {fmt_money_es(vuelto)}", parent=win)

    def quitar() -> None:
        sel = tree.selection()
        if not sel:
            return
        idx = tree.index(sel[0])
        pagos.pop(idx)
        tree.delete(sel[0])
        refrescar()

    def sin_pago() -> None:
        pagos.clear()
        for x in tree.get_children():
            tree.delete(x)
        refrescar()

    def pago_total(medio: str) -> None:
        sin_pago()
        forma.set(medio)
        if medio in ('Efectivo', 'Transferencia'):
            pagos.append({'fecha': hoy_str(), 'forma_pago': medio, 'monto': total, 'detalle': medio})
            tree.insert('', 'end', values=(medio, fmt_money_es(total), medio))
            refrescar()
        else:
            messagebox.showinfo('Cobro', f'Completá los datos del {medio} y presioná «Agregar pago».', parent=win)

    b1 = ttk.Button(atajos, text='Sin pago (queda pendiente)', command=sin_pago)
    b1.pack(side='left', padx=3)
    if anonimo:
        b1.state(['disabled'])
    ttk.Button(atajos, text='Pago total en Efectivo', command=lambda: pago_total('Efectivo')).pack(side='left', padx=3)
    ttk.Button(atajos, text='Pago total por Transferencia', command=lambda: pago_total('Transferencia')).pack(side='left', padx=3)
    ttk.Button(atajos, text='Pago total con Cheque', command=lambda: pago_total('Cheque')).pack(side='left', padx=3)
    ttk.Button(atajos, text='Pago total con ECHEQ', command=lambda: pago_total('ECHEQ')).pack(side='left', padx=3)

    btns = ttk.Frame(box)
    btns.grid(row=9, column=0, sticky='ew', pady=6)
    ttk.Button(btns, text='Agregar pago', command=agregar).pack(side='left')
    ttk.Button(btns, text='Quitar pago seleccionado', command=quitar).pack(side='left', padx=6)

    if anonimo:
        tk.Label(box, text=('Sin cliente seleccionado la venta es de contado: tiene que cobrarse por el total.' if es_venta else
                         'Sin cliente seleccionado la factura es de contado: tiene que cobrarse por el total.'),
                 fg='#b45309', font=('Segoe UI', 9, 'bold')).grid(row=8, column=0, sticky='w')

    def confirmar() -> None:
        if etiquetas:
            idx = etiquetas.index(tal_var.get()) if tal_var.get() in etiquetas else 0
            plan['talonario'] = tals[idx]
        err = aplicar_pagos_al_plan(plan, pagos)
        if err:
            messagebox.showwarning('Cobro', err, parent=win)
            return
        if es_venta:
            if not messagebox.askyesno('Confirmar venta', texto_confirmacion_venta(plan) + '\n\n¿Registrar la venta?', parent=win):
                return
        else:
            entorno = ''
            try:
                entorno = str((self._afip_load_cfg() or {}).get('env', '') or '')
            except Exception:
                pass
            if not messagebox.askyesno('Confirmar emisión', texto_resumen_confirmacion(plan, entorno) + '\n\n¿Emitir la factura?', parent=win):
                return
        win.destroy()
        on_confirm(plan)

    ttk.Button(btns, text='Cancelar', command=win.destroy).pack(side='right')
    ttk.Button(btns, text='FINALIZAR Y REGISTRAR' if es_venta else 'EMITIR FACTURA', command=confirmar).pack(side='right', padx=8)
    refrescar()
    _centrar_ventana(win)
    try:
        ent_monto.focus_set()
    except Exception:
        pass


# ------------------------ orquestación (hilos + polling) ----------------------
def _refrescar_historial(self: Any) -> None:
    """Si el Historial de ventas ya se abrió, lo marca para recargarse (y lo recarga si se está viendo)."""
    try:
        fn = getattr(self, '_gv52_hist_invalidar', None)
        if callable(fn):
            fn()
    except Exception:
        pass


def _ofrecer_imprimir_recibo(self: Any, recibo: dict | None, documento: str = 'recibo') -> None:
    """Pregunta si se imprime el recibo generado por el cobro (si lo hay)."""
    try:
        ruta = str((recibo or {}).get('ruta_pdf', '') or '')
        if not ruta or not os.path.exists(ruta):
            return
        num = (recibo or {}).get('numero')
        if documento == 'comprobante':
            txt = '¿Querés imprimir el comprobante de la venta ahora?'
            aviso = f'No se pudo imprimir automáticamente. El PDF quedó guardado en:\n{ruta}'
        else:
            txt = f'¿Querés imprimir el recibo N° {num} ahora?' if num else '¿Querés imprimir el recibo ahora?'
            aviso = 'No se pudo imprimir el recibo automáticamente. Podés abrir el PDF desde la pestaña Recibos.'
        if messagebox.askyesno('Imprimir ' + documento, txt, parent=self):
            if not imprimir_pdf(ruta):
                messagebox.showwarning('Imprimir', aviso, parent=self)
    except Exception:
        pass


def _finalizar_venta(self: Any) -> None:
    """FINALIZAR VENTA: misma lógica del paso 46 con la ventana centrada, compacta, con vuelto y opción de imprimir el recibo."""
    items = list(getattr(self, 'ventas_items', []) or [])
    if not items:
        messagebox.showwarning('Finalizar venta', 'No hay artículos cargados.', parent=self)
        return
    nombre = str(self.ventas_cliente_var.get() or '').strip()
    cli = buscar_cliente_exacto(self, nombre) if nombre else None
    if nombre and cli is None:
        messagebox.showwarning('Finalizar venta', 'El texto no coincide con un cliente existente.\n\n'
                               'Elegilo en el BUSCADOR DE CLIENTES o quitá el cliente para registrar una venta de contado sin cliente.', parent=self)
        return
    key = ''
    if cli is not None:
        try:
            key = str(self._cli_key_for_record(cli, ensure=True) or '').strip()
        except Exception:
            key = solo_digitos(cli.get('cuit', ''))
        if not key:
            messagebox.showerror('Finalizar venta', 'No se pudo obtener la clave del cliente.', parent=self)
            return
    sub, iva, total = totales_carrito(items)
    if total <= 0:
        messagebox.showwarning('Finalizar venta', 'El total de la venta es cero.', parent=self)
        return
    plan = {'tot': {'neto': sub, 'iva': iva, 'total': total}, 'cli_key': key, 'pagos': [], 'fecha': hoy_str(),
            'iva_aviso': descripcion_iva_modificado(items),
            'cli_fiscal': {'nombre': str(cli.get('nombre', '') or '') if cli is not None else 'CONSUMIDOR FINAL'}}

    def _confirmado(pl: dict) -> None:
        try:
            if cli is None:
                out = registrar_venta_contado(self, pl, items)
            else:
                out = registrar_venta(self, pl, cli, key, items)
        except Exception as exc:
            # La deuda ya pudo persistirse antes de un fallo de recibo; no reintentar a ciegas.
            messagebox.showerror('Finalizar venta', f'No se pudo completar la operación.\n\n{exc}\n\n'
                                 'Revisá Resúmenes de Cuenta antes de volver a intentarlo para evitar duplicar la venta.', parent=self)
            return
        pagado = _r2(sum(_r2(p['monto']) for p in pl.get('pagos', [])))
        self.ventas_items = []
        try:
            self.ventas_cliente_var.set(nombre)
        except Exception:
            pass
        try:
            self._gv_ventas_refresh()
        except Exception:
            pass
        _refrescar_historial(self)
        _refrescar_cuenta_cliente(self, {'cli_key': key or CF_KEY})
        if cli is None:
            try:
                self.after(180, self._fac_post_finalize_refresh_v30, 0)   # refresca Caja y demás vistas
            except Exception:
                pass
        if cli is None:
            num = (out.get('recibo') or {}).get('numero')
            msg = (f"Venta de contado registrada.\n\nTotal cobrado: $ {fmt_money_es(total)}\n"
                   f"Se generó el recibo N° {num} y un comprobante de venta (no es una factura).")
        else:
            msg = f"Venta registrada.\n\nTotal: $ {fmt_money_es(total)}\nPagado: $ {fmt_money_es(pagado)}\nSaldo pendiente: $ {fmt_money_es(max(0.0, total - pagado))}"
            num = (out.get('recibo') or {}).get('numero')
            msg += (f'\nSe generó el recibo N° {num} por el importe cobrado.' if pagado > 0 else '\nNo se generó recibo porque no hubo pagos.')
        if _r2(pl.get('vuelto')) > 0:
            msg = f"*** VUELTO A DAR: $ {fmt_money_es(pl['vuelto'])} ***\n\n" + msg
        messagebox.showinfo('Venta registrada', msg, parent=self)
        for w in out.get('warnings') or []:
            messagebox.showwarning('Cheques', str(w), parent=self)
        if cli is None:
            _ofrecer_imprimir_recibo(self, {'ruta_pdf': out.get('comprobante')}, 'comprobante')
        _ofrecer_imprimir_recibo(self, out.get('recibo'))

    _dialogo_cobro(self, plan, _confirmado, modo='venta')


def _permiso(self: Any, codigo: str, accion: str) -> bool:
    try:
        return bool(self._pro12b_tiene_permiso_accion(codigo, accion=accion, mostrar=True, parent=self))
    except Exception:
        return True


def _auditar(self: Any, plan: dict, resultado: str, detalle: str) -> None:
    try:
        if hasattr(self, '_pro11c_registrar_auditoria'):
            self._pro11c_registrar_auditoria(
                'VENTA_FACTURAR', 'VENTAS', detalle=detalle, entidad='FACTURA',
                resultado=resultado, extra={'op_id': plan.get('op_id'), 'origen': VERSION_PASO})
    except Exception:
        pass


def _facturar(self: Any) -> None:
    """Handler del botón FACTURAR."""
    if getattr(self, '_gv50_en_curso', False):
        messagebox.showinfo('Facturar', 'Ya hay una factura en proceso. Esperá a que termine.', parent=self)
        return
    if getattr(self, '_fac_emision_async_ctx', None):
        messagebox.showwarning('Facturar', 'Hay una emisión de factura en curso desde Facturación. Esperá a que termine.', parent=self)
        return
    if not _permiso(self, 'facturacion_emitir', 'Ventas: facturar'):
        return
    # ¿Quedó una operación a medias (con CAE ya emitido)? Hay que terminarla primero.
    pend = listar_pendientes()
    if pend:
        _ofrecer_reanudar(self, pend[0])
        return
    try:
        if bool(self._fac_modo_contingencia_activo()):
            messagebox.showwarning('Facturar', 'El modo contingencia manual está activo. Desactivalo (o usá la pestaña Facturación) '
                                   'para emitir con CAE desde Ventas.', parent=self)
            return
    except Exception:
        pass
    res = armar_plan(self, list(getattr(self, 'ventas_items', []) or []), self.ventas_cliente_var.get())
    if not res['ok']:
        messagebox.showwarning('Facturar', res['error'], parent=self)
        return
    plan = res['plan']

    def _tras_cobro(plan_confirmado: dict) -> None:
        if plan_confirmado['pagos'] and not _permiso(self, 'recibos_guardar_pdf', 'Ventas: registrar cobro'):
            return
        _iniciar_emision(self, plan_confirmado)

    _dialogo_cobro(self, plan, _tras_cobro)


def _abrir_progreso(self: Any, titulo: str, detalle: str) -> None:
    try:
        self._fac_emision_async_open(titulo, detalle)
    except Exception:
        pass


def _actualizar_progreso(self: Any, titulo: str | None, detalle: str | None) -> None:
    try:
        self._fac_emision_async_update(titulo, detalle)
    except Exception:
        pass


def _cerrar_progreso(self: Any) -> None:
    try:
        self._fac_emision_async_close()
    except Exception:
        pass


def _iniciar_emision(self: Any, plan: dict) -> None:
    self._gv50_en_curso = True
    guardar_pendiente_inicial = False  # el pendiente recién se crea al tener CAE (ver registrar_resultado_arca)
    _ = guardar_pendiente_inicial
    _auditar(self, plan, 'INICIO', f"Facturar desde Ventas: {plan['comp']['tipo']} a {plan['cli_fiscal']['nombre']} por {plan['tot']['total']}")
    _abrir_progreso(self, 'Emitiendo factura…', 'Conectando con ARCA y solicitando CAE…')
    cola: Queue = Queue()
    ctx = {'plan': plan, 'cola': cola}
    self._gv50_ctx = ctx

    def worker() -> None:
        cola.put({'kind': 'stage', 'title': 'Emitiendo factura…', 'detail': 'Esperando respuesta de ARCA. El programa sigue activo.'})
        out = fase_arca(self, plan)
        cola.put({'kind': 'arca', **out})

    try:
        threading.Thread(target=worker, name='VARITAMBO-ventas-facturar-arca', daemon=True).start()
        self.after(120, lambda: _poll(self))
    except Exception as exc:
        _terminar(self)
        messagebox.showerror('Facturar', f'No se pudo iniciar la emisión:\n\n{exc}', parent=self)


def _poll(self: Any) -> None:
    ctx = getattr(self, '_gv50_ctx', None)
    if not ctx:
        return
    cola: Queue = ctx['cola']
    plan = ctx['plan']
    final = None
    while True:
        try:
            msg = cola.get_nowait()
        except Empty:
            break
        k = msg.get('kind')
        if k == 'stage':
            _actualizar_progreso(self, msg.get('title'), msg.get('detail'))
        elif k in ('arca', 'registro'):
            final = msg
    if final is None:
        try:
            self.after(120, lambda: _poll(self))
        except Exception:
            pass
        return
    if final['kind'] == 'arca':
        _al_terminar_arca(self, plan, final)
    else:
        _al_terminar_registro(self, plan, final)


def _terminar(self: Any) -> None:
    self._gv50_en_curso = False
    self._gv50_ctx = None
    _cerrar_progreso(self)


def _al_terminar_arca(self: Any, plan: dict, out: dict) -> None:
    if not out.get('ok'):
        # ARCA falló: NO se guardó nada. El carrito queda intacto para reintentar.
        _terminar(self)
        _auditar(self, plan, 'ERROR', f"ARCA no autorizó: {out.get('error')}")
        messagebox.showerror(
            'ARCA - la factura NO se emitió',
            f"No se pudo emitir la factura:\n\n{out.get('error')}\n\n"
            'No se registró ningún movimiento (ni factura, ni resumen de cuenta, ni cobro, ni caja).\n'
            'La venta sigue cargada para que puedas reintentar.', parent=self)
        return
    registrar_resultado_arca(plan, out['resp'])
    _continuar_registro(self, plan)


def _continuar_registro(self: Any, plan: dict) -> None:
    """Ruta compartida por la emisión normal y por la reanudación."""
    ctx = getattr(self, '_gv50_ctx', None) or {}
    cola: Queue = ctx.get('cola') or Queue()
    self._gv50_ctx = {'plan': plan, 'cola': cola}
    data = plan['data']
    # La ruta del PDF se resuelve en el hilo principal (carpetas compartidas).
    try:
        if not data.get('_pdf_output_path'):
            data['_pdf_output_path'] = self._fac_pdf_output_path(plan['cli_fiscal'], data)
        data['_fac_skip_register_pdf_output'] = True
    except Exception as exc:
        _terminar(self)
        messagebox.showerror('Facturar', f'No se pudo preparar la ruta del comprobante:\n\n{exc}', parent=self)
        return
    _actualizar_progreso(self, 'Guardando factura…', 'Generando el PDF y registrando los movimientos en segundo plano…')

    def progreso(titulo: str, detalle: str = '') -> None:
        cola.put({'kind': 'stage', 'title': titulo, 'detail': detalle})

    def worker() -> None:
        try:
            out = fase_registro(self, plan, progress=progreso)
        except Exception as exc:  # no debería ocurrir: fase_registro captura por etapa
            out = {'ok': False, 'stage': 'INTERNO', 'error': str(exc), 'traceback': traceback.format_exc()}
        cola.put({'kind': 'registro', **out})

    try:
        threading.Thread(target=worker, name='VARITAMBO-ventas-facturar-registro', daemon=True).start()
        self.after(120, lambda: _poll(self))
    except Exception as exc:
        _terminar(self)
        messagebox.showerror('Facturar', f'No se pudo iniciar el guardado:\n\n{exc}', parent=self)


def _al_terminar_registro(self: Any, plan: dict, out: dict) -> None:
    _terminar(self)
    if not out.get('ok'):
        _auditar(self, plan, 'ERROR', f"Factura con CAE pero falló {out.get('stage')}: {out.get('error')}")
        _error_post_cae(self, plan, out)
        return
    # ---- Éxito -----------------------------------------------------------
    self.ventas_items = []
    try:
        self.ventas_cliente_var.set('')
    except Exception:
        pass
    try:
        self._gv_ventas_refresh()
    except Exception:
        pass
    _refrescar_historial(self)
    _auditar(self, plan, 'OK', f"{out.get('label')} total {out.get('total')} pagado {out.get('pagado')} ({out.get('estado_pago')})")
    try:
        self.after(180, self._fac_post_finalize_refresh_v30, 0)
    except Exception:
        pass
    _refrescar_cuenta_cliente(self, plan)
    rec = out['rec']
    lineas = [
        f"Factura emitida: {out.get('label')}",
        f"CAE: {rec.get('cae') or '-'}   |   Vto. CAE: {rec.get('cae_vto') or '-'}",
        '',
        f"Total: $ {fmt_money_es(out['total'])}",
        f"Pagado: $ {fmt_money_es(out['pagado'])}",
        f"Saldo pendiente: $ {fmt_money_es(out['saldo'])}",
        f"Estado: {out['estado_pago']}",
    ]
    if _r2(plan.get('vuelto')) > 0:
        lineas.insert(0, f"*** VUELTO A DAR: $ {fmt_money_es(plan['vuelto'])} ***\n")
    if plan.get('cli_key'):
        lineas.append('Registrada en el Resumen de Cuenta del cliente.')
    if out.get('recibo') and out['recibo'].get('numero'):
        lineas.append(f"Recibo N° {out['recibo']['numero']} generado por el cobro.")
    if out.get('pdf_error'):
        lineas.append('\n⚠ La factura quedó guardada pero falló la generación del PDF. Podés reimprimirla desde el historial de Facturación.')
    messagebox.showinfo('Factura emitida', '\n'.join(lineas), parent=self)
    for w in out.get('warnings') or []:
        if 'CHEQUES' in str(w).upper() or 'cheque' in str(w).lower():
            messagebox.showwarning('Cheques', str(w), parent=self)
    if out.get('pdf'):
        if messagebox.askyesno('Imprimir', '¿Querés imprimir la factura ahora?', parent=self):
            if not imprimir_pdf(out['pdf']):
                messagebox.showwarning('Imprimir', 'No se pudo imprimir automáticamente. Podés abrir el PDF desde el historial de Facturación.', parent=self)
    _ofrecer_imprimir_recibo(self, out.get('recibo'))


def _refrescar_cuenta_cliente(self: Any, plan: dict) -> None:
    key = plan.get('cli_key')
    if not key:
        return
    for nombre, args in (('_rec_cargar_historial', (key,)), ('_rec_docs_refrescar', ()), ('_res_refresh_all', ())):
        try:
            fn = getattr(self, nombre, None)
            if callable(fn):
                fn(*args)
        except Exception:
            pass


def _error_post_cae(self: Any, plan: dict, out: dict) -> None:
    rec_txt = ''
    data = plan.get('data') or {}
    if data.get('nro'):
        rec_txt = f"{data.get('tipo')} {int(solo_digitos(data.get('pto_vta', '0')) or 0):04d}-{int(solo_digitos(data.get('nro', '0')) or 0):08d}"
    etapa = {'GUARDADO': 'guardar la factura', 'RESUMEN': 'registrar la factura en el Resumen de Cuenta',
             'COBRO': 'registrar el cobro (recibo / caja / cheques)'}.get(out.get('stage'), 'completar el registro')
    texto = (f"ARCA AUTORIZÓ la factura {rec_txt} (CAE {data.get('cae')}), pero falló al {etapa}:\n\n{out.get('error')}\n\n"
             'NO vuelvas a emitir: ya existe un comprobante fiscal.\n'
             'Podés reintentar ahora; el programa completa sólo lo que falta, sin duplicar nada.\n\n¿Reintentar?')
    if messagebox.askretrycancel('Factura emitida - registro incompleto', texto, parent=self):
        self._gv50_en_curso = True
        self._gv50_ctx = {'plan': plan, 'cola': Queue()}
        _abrir_progreso(self, 'Completando registro…', 'Reanudando sin volver a emitir…')
        _continuar_registro(self, plan)
    else:
        messagebox.showinfo(
            'Pendiente de completar',
            'La operación quedó guardada como pendiente. La próxima vez que presiones FACTURAR '
            'el programa te va a ofrecer completarla antes de seguir.', parent=self)


def _ofrecer_reanudar(self: Any, plan: dict) -> None:
    data = plan.get('data') or {}
    texto = (f"Hay una factura de Ventas con CAE ya emitido que no terminó de registrarse:\n\n"
             f"Cliente: {plan.get('cli_fiscal', {}).get('nombre', '')}\n"
             f"Comprobante: {data.get('tipo')} {data.get('pto_vta')}-{data.get('nro')}   CAE {data.get('cae')}\n"
             f"Total: $ {fmt_money_es(plan.get('tot', {}).get('total', 0))}\n\n"
             'Hay que completarla primero para no duplicar movimientos. ¿Completarla ahora?')
    if not messagebox.askyesno('Operación pendiente', texto, parent=self):
        return
    self._gv50_en_curso = True
    self._gv50_ctx = {'plan': plan, 'cola': Queue()}
    _abrir_progreso(self, 'Completando registro…', 'Reanudando sin volver a emitir…')
    _continuar_registro(self, plan)


# ----------------------------------------------------------------------------
# Binding
# ----------------------------------------------------------------------------
def _leyendas_con_monotributo(original):
    """Agrega la leyenda de RG 5022 a las Facturas A emitidas a monotributistas."""
    def wrapper(self: Any, cli: dict, data: dict) -> list[str]:
        ley = list(original(self, cli, data))
        try:
            tipo = str((data or {}).get('tipo', '') or '').strip().upper()
            snap = (data or {}).get('_cliente_emitido_snapshot') or cli or {}
            cond = normalizar_condicion((snap or {}).get('cond_iva', '') or (cli or {}).get('cond_iva', ''))
            if tipo.endswith(' A') and cond == 'Monotributo' and LEYENDA_MONOTRIBUTO not in ley:
                ley.insert(0, LEYENDA_MONOTRIBUTO)
        except Exception:
            pass
        return ley
    wrapper._gv50_leyenda = True  # type: ignore[attr-defined]
    return wrapper


def bind_ventas_facturar_methods(cls: Any, filtrar_clientes=None) -> None:
    """Conecta el PASO 50 a ``GestorApp`` (se llama desde el programa principal)."""
    if filtrar_clientes is not None:
        cls._gv50_filtrar_clientes = staticmethod(filtrar_clientes)
    original_refresh = getattr(cls, '_gv_ventas_refresh', None)
    if callable(original_refresh) and not getattr(original_refresh, '_gv50', False):
        cls._gv50_refresh_original = original_refresh
        _refrescar_ventas._gv50 = True  # type: ignore[attr-defined]
        cls._gv_ventas_refresh = _refrescar_ventas
    cls._gv_ventas_crear_tab = _crear_tab_ventas
    cls._gv50_facturar = _facturar
    cls._gv_ventas_finalizar = _finalizar_venta
    cls._gv50_actualizar_info_cliente = _actualizar_info_cliente
    orig_ley = getattr(cls, '_fac_leyendas_fiscales', None)
    if callable(orig_ley) and not getattr(orig_ley, '_gv50_leyenda', False):
        cls._fac_leyendas_fiscales = _leyendas_con_monotributo(orig_ley)
