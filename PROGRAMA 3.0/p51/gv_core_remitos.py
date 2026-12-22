# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import hashlib
import json
import os
import traceback
import time
import threading
from types import SimpleNamespace
from queue import Queue, Empty
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog

import gv_core_config as cfg
from gv_core_logs import log_event, log_exception
from gv_core_utils import (
    abrir_pdf,
    fmt_money_es,
    hoy_str,
    parse_fecha_ddmmyyyy,
    safe_float,
    sanitize_name,
    solo_digitos,
    resolver_ruta_archivo_generado,
)
from gv_core_shared_files import build_shared_document_folder, register_generated_file
from gv_core_ctacte import _gv_ctacte_item_index, _gv_tag_por_id, _gv_tag_por_ids
from gv_core_services import (
    producto_precio_lista_info,
    stock_get_actual,
    _collection_payload_for_persist,
    _persist_payloads,
    _producto_buscar_para_stock,
    _productos_ensure_root,
    _refresh_ui_domains,
    _snapshot_attr,
    _stock_ensure_root,
    _stock_recalcular_producto,
    _stock_recalcular_productos,
    _stock_build_map,
    _costos_recalcular_desde_historial,
)


REMITOS_DEFAULT = {'_meta': {'next_id': 1, 'next_num': 1}, 'items': []}
REM_CONSUMIDOR_FINAL_KEY = '__REM_CONSUMIDOR_FINAL__'
REM_LOCK_STALE_SECONDS = 8 * 3600
REM_SYNC_POLL_MS = 2800

REM_UI_DEBOUNCE_MS = 160
REM_SYNC_IDLE_MS = 15000
REM_SYNC_HIDDEN_MS = 90000
REM_TREE_ASYNC_THRESHOLD = 180
REM_TREE_CHUNK_SIZE = 120
REM_COST_DEFER_MS = 220


_REM_DIAG_LOCK = threading.Lock()

def _rem_diag_timing(etapa: str, segundos: float | None = None, detalle: str = ''):
    """Diagnóstico local de tiempos; no depende de PostgreSQL ni de la UI."""
    try:
        base = os.path.dirname(os.path.abspath(__file__))
        folder = os.path.join(base, 'LOGS')
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, 'DIAGNOSTICO_REMITOS_TIEMPOS.log')
        stamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')[:-3]
        dur = '' if segundos is None else f' | duracion={float(segundos):.3f}s'
        extra = f' | {str(detalle)}' if detalle else ''
        line = f'{stamp} | {etapa}{dur}{extra}\n'
        with _REM_DIAG_LOCK:
            with open(path, 'a', encoding='utf-8') as f:
                f.write(line)
    except Exception:
        pass



def _rem_strip_runtime_caches_from_remitos_root(root):
    """Limpia campos temporales de pantalla antes de persistir Remitos.

    Estos campos solo sirven para acelerar/reconstruir la grilla de remitos abiertos.
    Si se guardan junto al registro, al volver a abrir un remito puede verse una
    grilla vieja aunque el PDF haya salido actualizado.
    """
    if not isinstance(root, dict):
        return root
    for row in list(root.get('items') or []):
        if not isinstance(row, dict):
            continue
        row.pop('_runtime_display_items_cache', None)
        row.pop('_runtime_entregas_cache', None)
        for item in list(row.get('items') or []):
            if isinstance(item, dict):
                for key in ('_saved', '_pending_qty', '_saved_qty_original', '_source_index', '_runtime_display_items_cache', '_runtime_entregas_cache'):
                    item.pop(key, None)
        for ev in list(row.get('entregas') or row.get('historial_entregas') or []):
            if isinstance(ev, dict):
                ev.pop('_runtime_display_items_cache', None)
                ev.pop('_runtime_entregas_cache', None)
    return root



def _rem_stock_movs_for_record(app, remito_id: int) -> list[dict]:
    """Devuelve movimientos de stock reales asociados a un remito.

    Sirve también para recuperar remitos abiertos que en versiones anteriores
    podían haber actualizado PDF/stock pero no el registro visible de items por
    trabajar sobre una copia vieja del remito.
    """
    try:
        remito_id = int(remito_id or 0)
    except Exception:
        remito_id = 0
    if remito_id <= 0:
        return []
    try:
        stock_root = _stock_ensure_root(app)
    except Exception:
        stock_root = getattr(app, 'stock_movimientos', {}) or {}
    out = []
    for mv in list((stock_root or {}).get('movs') or []):
        if not isinstance(mv, dict):
            continue
        try:
            if int(mv.get('origen_remito_id') or 0) != remito_id:
                continue
        except Exception:
            continue
        if str(mv.get('origen_tipo', '') or '').strip().upper() != 'REMITO':
            continue
        if str(mv.get('tipo', '') or '').strip().upper() != 'SALIDA':
            continue
        out.append(mv)
    return out


def _rem_repair_record_items_from_stock_movs(app, row: dict | None, *, persist_marker: bool = True) -> bool:
    """Repara, de forma conservadora, items viejos de remitos abiertos.

    Corrige el caso detectado en V118ZZE: cambios de cantidad/quitar linea que
    llegaron a PDF y stock, pero el registro de Remitos quedó con items viejos.
    La fuente de verdad para este rescate son los movimientos de stock vigentes
    del mismo remito. No inventa precios: conserva precio/IVA/unidad de la línea
    anterior cuando existe y solo ajusta cantidad o elimina líneas que ya no
    tienen movimiento vigente.
    """
    if not isinstance(row, dict):
        return False
    try:
        rem_id = int(row.get('id') or 0)
    except Exception:
        rem_id = 0
    if rem_id <= 0:
        return False
    estado = str(row.get('estado', '') or '').strip().upper()
    if estado and estado != 'ABIERTO':
        return False
    if bool(row.get('facturado', False)):
        return False
    movs = _rem_stock_movs_for_record(app, rem_id)
    if not movs:
        return False
    actual_ids = []
    qty_by_pid: dict[int, float] = {}
    for mv in movs:
        try:
            mid = int(mv.get('id') or 0)
        except Exception:
            mid = 0
        if mid > 0:
            actual_ids.append(mid)
        try:
            pid = int(mv.get('producto_id') or 0)
        except Exception:
            pid = 0
        qty = abs(safe_float(mv.get('cantidad', 0.0)))
        if pid > 0 and qty > 0:
            qty_by_pid[pid] = qty_by_pid.get(pid, 0.0) + qty
    if not qty_by_pid:
        return False
    saved_ids = []
    for raw in list(row.get('stock_mov_ids') or []):
        try:
            val = int(raw or 0)
        except Exception:
            val = 0
        if val > 0:
            saved_ids.append(val)
    existing_items = [copy.deepcopy(it) for it in list(row.get('items') or []) if isinstance(it, dict)]
    qty_items_by_pid: dict[int, float] = {}
    item_templates_by_pid: dict[int, dict] = {}
    duplicate_pid = set()
    for it in existing_items:
        try:
            pid = int(it.get('producto_id') or 0)
        except Exception:
            pid = 0
        if pid <= 0:
            continue
        qty_items_by_pid[pid] = qty_items_by_pid.get(pid, 0.0) + abs(safe_float(it.get('cantidad', 0.0)))
        if pid in item_templates_by_pid:
            duplicate_pid.add(pid)
        else:
            item_templates_by_pid[pid] = it
    ids_changed = sorted(saved_ids) != sorted(actual_ids)
    qty_changed = False
    if set(qty_items_by_pid.keys()) != set(qty_by_pid.keys()):
        qty_changed = True
    else:
        for pid, qty in qty_by_pid.items():
            if abs(safe_float(qty_items_by_pid.get(pid, 0.0)) - safe_float(qty)) > 0.000001:
                qty_changed = True
                break
    if not ids_changed and not qty_changed:
        return False
    # Si hay líneas duplicadas del mismo producto en el registro viejo, no es seguro
    # reconstruir precio/IVA sin el detalle original. En ese caso solo sincronizamos
    # stock_mov_ids para evitar falsas reparaciones destructivas.
    if duplicate_pid:
        if ids_changed:
            row['stock_mov_ids'] = sorted(actual_ids)
            row['updated_at'] = datetime.now().isoformat(timespec='seconds')
            if persist_marker:
                row.setdefault('avisos_remito', [])
                try:
                    row['avisos_remito'].append('Se detectaron movimientos de stock más nuevos que los items, pero no se repararon por líneas duplicadas del mismo producto.')
                except Exception:
                    pass
            return True
        return False
    repaired_items = []
    productos_idx = {}
    try:
        productos_idx = _rem_products_index_get(app).get('by_id') or {}
    except Exception:
        productos_idx = {}
    for pid, qty in sorted(qty_by_pid.items(), key=lambda kv: kv[0]):
        base = copy.deepcopy(item_templates_by_pid.get(pid) or {})
        if not base:
            prod = productos_idx.get(pid) if isinstance(productos_idx, dict) else None
            base = {
                'producto_id': pid,
                'codigo': str((prod or {}).get('codigo_interno', '') or (prod or {}).get('codigo', '') or ''),
                'descripcion': str((prod or {}).get('descripcion', '') or f'Producto ID {pid}'),
                'unidad': _rem_producto_unidad(prod, 'UNIDAD'),
                'precio_unit': 0.0,
                'iva_pct': safe_float(row.get('iva_pct_default', 0.0)),
            }
        base = _rem_strip_runtime_item_fields(base)
        base['producto_id'] = pid
        base['cantidad'] = qty
        repaired_items.append(_rem_rebuild_item_amounts(base))
    qty_total, subtotal_neto, iva_total, total_general = _rem_calc_amounts(repaired_items)
    row['items'] = repaired_items
    row['stock_mov_ids'] = sorted(actual_ids)
    row['cantidad_total'] = qty_total
    row['subtotal_neto'] = subtotal_neto
    row['iva_total'] = iva_total
    row['total'] = total_general
    row['updated_at'] = datetime.now().isoformat(timespec='seconds')
    try:
        row['revision'] = int(row.get('revision', 0) or 0) + 1
    except Exception:
        row['revision'] = 1
    if persist_marker:
        try:
            _rem_append_row_audit(row, 'REMITO_REPARAR_ITEMS_STOCK_REAL', actor=_rem_actor(app, scope='REMITOS_AUDIT'), detalle='Se sincronizaron items visibles con los movimientos de stock vigentes del remito.', extra={'stock_mov_ids': sorted(actual_ids)})
        except Exception:
            pass
    return True


def _rem_repair_open_records_from_stock_movs(app) -> bool:
    root = _rem_ensure_root(app)
    changed = False
    for row in list(root.get('items') or []):
        if _rem_repair_record_items_from_stock_movs(app, row):
            changed = True
    return changed



def _rem_pdf_decode_literal_string(raw: str) -> str:
    out = bytearray()
    i = 0
    while i < len(raw):
        ch = raw[i]
        if ch != '\\':
            out.extend(ch.encode('latin1', errors='ignore'))
            i += 1
            continue
        i += 1
        if i >= len(raw):
            break
        esc = raw[i]
        if esc in 'nrtbf':
            out.extend({'n': b'\n', 'r': b'\r', 't': b'\t', 'b': b'\b', 'f': b'\f'}[esc])
            i += 1
        elif esc in '\\()':
            out.extend(esc.encode('latin1', errors='ignore'))
            i += 1
        elif esc in '\r\n':
            # Continuación de línea PDF: se ignora el salto escapado.
            if esc == '\r' and i + 1 < len(raw) and raw[i + 1] == '\n':
                i += 2
            else:
                i += 1
        elif esc in '01234567':
            digits = esc
            i += 1
            for _ in range(2):
                if i < len(raw) and raw[i] in '01234567':
                    digits += raw[i]
                    i += 1
                else:
                    break
            try:
                out.append(int(digits, 8) & 0xFF)
            except Exception:
                pass
        else:
            out.extend(esc.encode('latin1', errors='ignore'))
            i += 1
    data = bytes(out)
    for enc in ('utf-8', 'latin1'):
        try:
            return data.decode(enc, errors='replace')
        except Exception:
            continue
    return str(data, errors='replace')


def _rem_pdf_extract_strings_from_content(data: bytes) -> list[str]:
    text = data.decode('latin1', errors='ignore')
    tokens: list[str] = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == '(':
            i += 1
            depth = 1
            buf = []
            while i < n and depth > 0:
                c = text[i]
                if c == '\\':
                    if i + 1 < n:
                        buf.append(c)
                        buf.append(text[i + 1])
                        i += 2
                    else:
                        i += 1
                    continue
                if c == '(':
                    depth += 1
                    buf.append(c)
                    i += 1
                    continue
                if c == ')':
                    depth -= 1
                    if depth <= 0:
                        i += 1
                        break
                    buf.append(c)
                    i += 1
                    continue
                buf.append(c)
                i += 1
            val = _rem_pdf_decode_literal_string(''.join(buf))
            val = ' '.join(str(val or '').replace('\xa0', ' ').split())
            if val:
                tokens.append(val)
            continue
        if ch == '<' and i + 1 < n and text[i + 1] != '<':
            j = text.find('>', i + 1)
            if j > i:
                hx = ''.join(text[i + 1:j].split())
                if hx and len(hx) >= 2 and all(c in '0123456789abcdefABCDEF' for c in hx):
                    if len(hx) % 2:
                        hx += '0'
                    try:
                        raw = bytes.fromhex(hx)
                        if raw.startswith(b'\xfe\xff'):
                            val = raw[2:].decode('utf-16-be', errors='replace')
                        else:
                            val = raw.decode('latin1', errors='replace')
                        val = ' '.join(str(val or '').replace('\xa0', ' ').split())
                        if val:
                            tokens.append(val)
                    except Exception:
                        pass
                i = j + 1
                continue
        i += 1
    return tokens


def _rem_pdf_text_tokens(path: str) -> list[str]:
    """Extractor liviano de texto para PDFs propios generados con ReportLab.

    Se usa solo como rescate de remitos viejos donde el PDF quedó actualizado,
    pero el registro persistido quedó con items/cantidades anteriores.
    No depende de paquetes externos.
    """
    import base64
    import re
    import zlib
    path = str(path or '').strip()
    if not path or not os.path.exists(path):
        return []
    try:
        data = open(path, 'rb').read()
    except Exception:
        return []
    tokens: list[str] = []
    for match in re.finditer(br'stream\r?\n(.*?)\r?\nendstream', data, flags=re.S):
        raw = match.group(1).strip(b'\r\n')
        header = data[max(0, match.start() - 900):match.start()]
        decoded = raw
        try:
            if b'ASCII85Decode' in header or b'/A85' in header:
                decoded = base64.a85decode(decoded.strip(), adobe=True)
        except Exception:
            pass
        try:
            if b'FlateDecode' in header or b'/Fl' in header:
                decoded = zlib.decompress(decoded)
        except Exception:
            pass
        try:
            tokens.extend(_rem_pdf_extract_strings_from_content(decoded))
        except Exception:
            continue
    return tokens


def _rem_parse_number_es(value: object) -> float:
    txt = str(value if value is not None else '').strip()
    if not txt:
        return 0.0
    txt = txt.replace('$', '').replace(' ', '')
    # 1.234,56 -> 1234.56 ; 1234.56 se conserva.
    if ',' in txt:
        txt = txt.replace('.', '').replace(',', '.')
    try:
        return float(txt)
    except Exception:
        return safe_float(value, 0.0)


def _rem_pdf_items_parse(path: str) -> list[dict]:
    toks = _rem_pdf_text_tokens(path)
    if not toks:
        return []
    # Buscamos la primera tabla principal de items. El PDF tiene ORIGINAL y DUPLICADO;
    # tomamos la primera copia y cortamos al resumen.
    header_sets = [
        ('Fecha', 'Código', 'Descripción', 'Unidad', 'Cant.', 'Precio unit.', 'IVA%', 'Total c/IVA'),
        ('Fecha', 'Código', 'Descripción', 'Unidad', 'Cant.'),
    ]
    best_start = -1
    best_headers: tuple[str, ...] | None = None
    for headers in header_sets:
        hlen = len(headers)
        for i in range(0, max(0, len(toks) - hlen + 1)):
            if tuple(toks[i:i + hlen]) == headers:
                best_start = i + hlen
                best_headers = headers
                break
        if best_start >= 0:
            break
    if best_start < 0 or not best_headers:
        return []
    stop_words = {'Cantidad total', 'Subtotal neto', 'IVA', 'Total valorizado', 'Historial de entregas', 'Documento interno de entrega / remito. No reemplaza comprobante fiscal.', 'REMITO'}
    segment = []
    for tok in toks[best_start:]:
        if tok in stop_words or str(tok).startswith('Cantidad total'):
            break
        segment.append(tok)
    col_count = len(best_headers)
    if col_count not in (5, 8):
        return []
    rows = []
    i = 0
    while i + col_count <= len(segment):
        chunk = segment[i:i + col_count]
        fecha, codigo, desc, unidad, cant = chunk[:5]
        # Si la fila quedó corrida por un salto raro, abandonamos antes de inventar datos.
        if not str(desc).strip() or not str(cant).strip():
            break
        row = {
            'fecha_entrega': str(fecha or '').strip(),
            'codigo': str(codigo or '').strip(),
            'descripcion': str(desc or '').strip(),
            'unidad': str(unidad or 'UNIDAD').strip() or 'UNIDAD',
            'cantidad': abs(_rem_parse_number_es(cant)),
        }
        if col_count == 8:
            row['precio_unit'] = _rem_parse_number_es(chunk[5])
            row['iva_pct'] = _rem_parse_number_es(str(chunk[6]).replace('%', ''))
        rows.append(row)
        i += col_count
    return [r for r in rows if safe_float(r.get('cantidad', 0.0)) > 0]


def _rem_item_match_key(row: dict | None) -> tuple[str, str]:
    row = row if isinstance(row, dict) else {}
    codigo = str(row.get('codigo', '') or '').strip().casefold()
    desc = str(row.get('descripcion', '') or '').strip().casefold()
    unidad = str(row.get('unidad', '') or '').strip().casefold()
    return codigo, f'{desc}|{unidad}'


def _rem_build_items_from_pdf_rows(app, record: dict, pdf_rows: list[dict]) -> list[dict]:
    existing = [_rem_strip_runtime_item_fields(it) for it in list(record.get('items') or []) if isinstance(it, dict)]
    by_code: dict[str, list[dict]] = {}
    by_desc: dict[str, list[dict]] = {}
    for it in existing:
        code_key, desc_key = _rem_item_match_key(it)
        if code_key:
            by_code.setdefault(code_key, []).append(it)
        if desc_key.strip('|'):
            by_desc.setdefault(desc_key, []).append(it)
    productos_idx = {}
    try:
        productos_idx = _rem_products_index_get(app)
    except Exception:
        productos_idx = {}
    out: list[dict] = []
    for pdf_row in pdf_rows:
        code_key, desc_key = _rem_item_match_key(pdf_row)
        base = None
        if code_key and len(by_code.get(code_key, [])) == 1:
            base = copy.deepcopy(by_code[code_key][0])
        elif desc_key and len(by_desc.get(desc_key, [])) == 1:
            base = copy.deepcopy(by_desc[desc_key][0])
        else:
            prod = None
            if code_key:
                prod = (productos_idx.get('by_code') or {}).get(code_key)
            if not prod:
                prod = _rem_find_producto(app, codigo=pdf_row.get('codigo', ''), descripcion=pdf_row.get('descripcion', ''))
            if isinstance(prod, dict):
                base = {
                    'producto_id': int(prod.get('id') or 0),
                    'codigo': str(prod.get('codigo_interno', '') or prod.get('codigo', '') or pdf_row.get('codigo', '') or ''),
                    'descripcion': str(prod.get('descripcion', '') or pdf_row.get('descripcion', '') or ''),
                    'unidad': _rem_producto_unidad(prod, str(pdf_row.get('unidad', '') or 'UNIDAD')),
                    'precio_unit': safe_float(pdf_row.get('precio_unit', 0.0)),
                    'iva_pct': _rem_safe_iva_pct(pdf_row.get('iva_pct', record.get('iva_pct_default', 0.0)), record.get('iva_pct_default', 0.0)),
                }
        if not isinstance(base, dict):
            raise ValueError(f"No se pudo vincular el item del PDF con Productos: {pdf_row.get('codigo','')} - {pdf_row.get('descripcion','')}")
        base = _rem_strip_runtime_item_fields(base)
        base['codigo'] = str(pdf_row.get('codigo', '') or base.get('codigo', '') or '')
        base['descripcion'] = str(pdf_row.get('descripcion', '') or base.get('descripcion', '') or '')
        base['unidad'] = str(pdf_row.get('unidad', '') or base.get('unidad', '') or 'UNIDAD')
        base['cantidad'] = abs(safe_float(pdf_row.get('cantidad', 0.0)))
        base['fecha_entrega'] = str(pdf_row.get('fecha_entrega', '') or base.get('fecha_entrega', '') or record.get('fecha_ultima_entrega', '') or record.get('fecha', '') or hoy_str())
        if 'precio_unit' in pdf_row:
            base['precio_unit'] = safe_float(pdf_row.get('precio_unit', base.get('precio_unit', 0.0)))
        if 'iva_pct' in pdf_row:
            base['iva_pct'] = _rem_safe_iva_pct(pdf_row.get('iva_pct', base.get('iva_pct', 0.0)), base.get('iva_pct', 0.0))
        out.append(_rem_rebuild_item_amounts(base))
    return _rem_merge_item_rows([], out)


def _rem_items_visible_sig(items: list[dict] | None) -> tuple:
    return tuple(_rem_item_sig_for_edit(it) for it in list(items or []) if isinstance(it, dict))


def _rem_apply_repaired_items(self, row: dict, repaired_items: list[dict], *, source: str = 'PDF') -> bool:
    if not isinstance(row, dict):
        raise ValueError('Seleccioná un remito válido.')
    if bool(row.get('facturado', False)):
        raise ValueError('No se puede reparar un remito ya facturado desde PDF.')
    # El proxy del worker ya trabaja sobre colecciones aisladas. Volver a copiar
    # cuatro historiales completos para rollback duplica CPU/memoria y compite con
    # el hilo de Tk por el GIL, haciendo que la ventana parezca tildada.
    if _background_prepare:
        productos_snapshot = stock_snapshot = resumenes_snapshot = remitos_snapshot = None
    else:
        productos_snapshot = _snapshot_attr(self, 'productos')
        stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
        resumenes_snapshot = _snapshot_attr(self, 'resumenes')
        remitos_snapshot = _snapshot_attr(self, 'remitos')
    try:
        _productos_ensure_root(self)
        stock_root = _stock_ensure_root(self)
        rem_root = _rem_ensure_root(self)
        fecha = str(row.get('fecha_ultima_entrega', '') or row.get('fecha', '') or hoy_str())
        numero = str(row.get('numero', '') or '')
        rem_id = int(row.get('id') or 0)
        now_iso = datetime.now().isoformat(timespec='seconds')
        afectados = set(_rem_revert_stock_for_rebuild(self, row))
        stock_ids = []
        for src in list(repaired_items or []):
            qty = abs(safe_float(src.get('cantidad', 0.0)))
            if qty <= 0:
                continue
            prod = _rem_find_producto_by_id(self, int(src.get('producto_id') or 0)) or _rem_find_producto(self, codigo=src.get('codigo', ''), descripcion=src.get('descripcion', ''))
            if not prod:
                raise ValueError(f"No se encontró el producto para reparar stock: {src.get('codigo','') or src.get('descripcion','')}")
            pid = int(prod.get('id') or 0)
            src['producto_id'] = pid
            current = safe_float(stock_map.get(pid, 0.0))
            final = current - qty
            meta_stock = stock_root.setdefault('_meta', {})
            mov_id = int(meta_stock.get('next_id', 1) or 1)
            meta_stock['next_id'] = mov_id + 1
            stock_root.setdefault('movs', []).append({
                'id': mov_id,
                'producto_id': pid,
                'tipo': 'SALIDA',
                'fecha': fecha,
                'cantidad': -qty,
                'ajuste_objetivo': None,
                'motivo': f'REMITO {numero} - reparación desde {source}',
                'obs': 'Reparación conservadora de remito antiguo desde PDF guardado',
                'stock_previo': current,
                'stock_final': final,
                'creado': now_iso,
                'actualizado': now_iso,
                'origen_tipo': 'REMITO',
                'origen_remito_id': rem_id,
                'origen_numero': numero,
            })
            stock_ids.append(mov_id)
            afectados.add(pid)
        productos_afectados = sorted({int(x) for x in afectados if int(x) > 0})
        if productos_afectados:
            _stock_recalcular_productos(self, productos_afectados)
        qty_total, subtotal_neto, iva_total, total_val = _rem_calc_amounts(repaired_items)
        ctacte_item_ids = list(row.get('ctacte_item_ids') or [])
        if str(row.get('modo', '') or '').strip().upper() == 'CTACTE' and total_val > 0:
            ctacte_item_ids = _rem_ctacte_sync(self, str(row.get('cliente_key', '') or ''), numero, fecha, rem_id, total_val, existing_ids=ctacte_item_ids)
        row.update({
            'items': [_rem_rebuild_item_amounts(_rem_strip_runtime_item_fields(it)) for it in repaired_items],
            'cantidad_total': qty_total,
            'subtotal_neto': subtotal_neto,
            'iva_total': iva_total,
            'total': total_val,
            'stock_mov_ids': stock_ids,
            'ctacte_item_ids': ctacte_item_ids,
            'stock_revertido': False,
            'ctacte_revertido': False,
            'updated_at': now_iso,
            'updated_by': _rem_current_user_name(self),
            'updated_by_owner': _rem_owner_id(self),
            'revision': int(row.get('revision', 0) or 0) + 1,
        })
        row.pop('_runtime_display_items_cache', None)
        row.pop('_runtime_entregas_cache', None)
        _rem_register_audit(self, 'REMITO_REPARAR_DESDE_PDF', row=row, detalle=f'Remito {numero} reparado desde PDF guardado. Items={len(repaired_items)}', extra={'source': source, 'items': len(repaired_items), 'total': total_val})
        row = _rem_commit_record_to_root(self, row)
        payloads = {'remitos': self.remitos, 'stock_movimientos': self.stock_movimientos, 'productos': self.productos}
        if str(row.get('modo', '') or '').strip().upper() == 'CTACTE':
            payloads['resumenes'] = self.resumenes
        _rem_persist_payloads(self, payloads)
        try:
            pdf_path = str(row.get('pdf_path', '') or '').strip()
            if pdf_path:
                _rem_generar_pdf(self, row, pdf_path)
                _rem_registrar_pdf_generado(self, row, pdf_path)
        except Exception as pdf_exc:
            try:
                log_exception('REMITOS', 'REMITO_REPARAR_DESDE_PDF_REGENERAR', pdf_exc)
            except Exception:
                pass
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        _rem_refrescar_combo_abiertos(self)
        _rem_refrescar_lista_hist_clientes(self)
        _rem_hist_refrescar(self)
        return True
    except Exception:
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        raise


def _rem_reparar_remito_abierto_desde_pdf(self):
    label = str(getattr(self, 'rem_abierto_sel_var', tk.StringVar()).get() or '').strip()
    rid = int((getattr(self, '_rem_open_map', {}) or {}).get(label) or 0)
    row = _rem_find_record_by_id(self, rid, refresh=True) if rid > 0 else None
    if not isinstance(row, dict):
        messagebox.showwarning('Remitos', 'Seleccioná primero el remito abierto que querés reparar.')
        return
    try:
        if bool(row.get('facturado', False)):
            messagebox.showwarning('Remitos', 'No se puede reparar desde PDF un remito ya facturado.')
            return
        pdf_path = str(row.get('pdf_path', '') or '').strip()
        pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showwarning('Remitos', 'Este remito no tiene PDF guardado accesible para reparar los cambios viejos.')
            return
        pdf_rows = _rem_pdf_items_parse(pdf_path)
        if not pdf_rows:
            messagebox.showwarning('Remitos', 'No pude leer una tabla de ítems válida desde el PDF guardado. En ese caso hay que corregir el remito manualmente.')
            return
        repaired = _rem_build_items_from_pdf_rows(self, row, pdf_rows)
        if not repaired:
            messagebox.showwarning('Remitos', 'El PDF no contiene ítems reparables.')
            return
        old_sig = _rem_items_visible_sig(list(row.get('items') or []))
        new_sig = _rem_items_visible_sig(repaired)
        if old_sig == new_sig:
            messagebox.showinfo('Remitos', 'El PDF y el programa ya tienen los mismos ítems/cantidades visibles.')
            return
        resumen = []
        for it in repaired[:8]:
            resumen.append(f"- {it.get('codigo','') or ''} {it.get('descripcion','') or ''}: {fmt_money_es(safe_float(it.get('cantidad', 0.0)))}")
        if len(repaired) > 8:
            resumen.append(f"- ... y {len(repaired) - 8} ítem(s) más")
        msg = (
            'Se encontraron ítems/cantidades en el PDF que no coinciden con lo que muestra el programa.\n\n'
            'Esto sirve para recuperar remitos antiguos que habían quedado bien en PDF pero viejos en pantalla.\n\n'
            + '\n'.join(resumen) +
            '\n\n¿Querés reemplazar los ítems visibles del programa por los del PDF y recalcular stock/cuenta corriente de ese remito?'
        )
        if not messagebox.askyesno('Remitos', msg):
            return
        _rem_apply_repaired_items(self, row, repaired, source='PDF')
        _rem_aplicar_record_a_formulario(self, _rem_find_record_by_id(self, int(row.get('id') or 0), refresh=True), dejar_abierto=True)
        messagebox.showinfo('Remitos', 'Remito reparado desde el PDF correctamente. Ahora los ítems/cantidades del programa deberían coincidir con el PDF.')
    except Exception as exc:
        try:
            log_exception('REMITOS', 'REMITO_REPARAR_DESDE_PDF', exc)
        except Exception:
            pass
        messagebox.showerror('Remitos', str(exc))


def _rem_commit_record_to_root(app, record: dict | None) -> dict | None:
    """Asegura que el registro actualizado esté dentro de self.remitos.

    Evita el bug donde se modificaba una referencia vieja: el PDF tomaba los
    cambios, pero el payload persistido seguía conteniendo el remito anterior.
    """
    if not isinstance(record, dict):
        return record
    root = _rem_ensure_root(app)
    items = root.setdefault('items', [])
    try:
        rid = int(record.get('id') or 0)
    except Exception:
        rid = 0
    for idx, row in enumerate(list(items)):
        if not isinstance(row, dict):
            continue
        try:
            same_id = rid > 0 and int(row.get('id') or 0) == rid
        except Exception:
            same_id = False
        if same_id:
            if row is not record:
                clean = copy.deepcopy(record)
                _rem_strip_runtime_caches_from_remitos_root({'items': [clean]})
                row.clear()
                row.update(clean)
                return row
            return record
    clean = copy.deepcopy(record)
    _rem_strip_runtime_caches_from_remitos_root({'items': [clean]})
    items.append(clean)
    return clean

def _rem_persist_payloads(app, payloads):
    payloads = payloads or {}
    if isinstance(payloads, dict) and 'remitos' in payloads:
        _rem_strip_runtime_caches_from_remitos_root(payloads.get('remitos'))
        try:
            _rem_strip_runtime_caches_from_remitos_root(getattr(app, 'remitos', None))
        except Exception:
            pass
    return _persist_payloads(app, payloads)


def _rem_numero_normalizar(value: object) -> str:
    return str(value if value is not None else '').strip()


def _rem_numero_key(value: object) -> str:
    return _rem_numero_normalizar(value).casefold()


def _rem_numero_existe(rem_root: dict | None, numero: str, *, exclude_id: int = 0) -> bool:
    key = _rem_numero_key(numero)
    if not key:
        return False
    for row in list((rem_root or {}).get('items') or []):
        if not isinstance(row, dict):
            continue
        try:
            if exclude_id and int(row.get('id') or 0) == int(exclude_id):
                continue
        except Exception:
            pass
        if _rem_numero_key(row.get('numero', '')) == key:
            return True
    return False


def _rem_numero_sync_next(rem_meta: dict, numero: str):
    try:
        digits = solo_digitos(numero)
        if not digits:
            return
        n = int(digits)
        if n > 0:
            rem_meta['next_num'] = max(int(rem_meta.get('next_num', 1) or 1), n + 1)
    except Exception:
        pass


def _rem_sync_numero_en_movimientos_stock(self, rem_id: int, numero_anterior: str, numero_nuevo: str):
    if int(rem_id or 0) <= 0:
        return
    numero_anterior = str(numero_anterior or '').strip()
    numero_nuevo = str(numero_nuevo or '').strip()
    if not numero_nuevo or numero_anterior == numero_nuevo:
        return
    try:
        stock_root = _stock_ensure_root(self)
        for mv in list(stock_root.get('movs') or []):
            if not isinstance(mv, dict):
                continue
            if str(mv.get('origen_tipo', '') or '').strip().upper() != 'REMITO':
                continue
            try:
                if int(mv.get('origen_remito_id') or 0) != int(rem_id):
                    continue
            except Exception:
                continue
            mv['origen_numero'] = numero_nuevo
            motivo = str(mv.get('motivo', '') or '').strip()
            if not motivo or motivo == f'REMITO {numero_anterior}' or motivo.startswith('REMITO '):
                mv['motivo'] = f'REMITO {numero_nuevo}'
    except Exception:
        pass


def _rem_invalidate_runtime_caches(self, *sections):
    wanted = {str(x or '').strip().lower() for x in sections if str(x or '').strip()}
    if not wanted:
        wanted = {'clientes', 'productos', 'remitos', 'ui'}
    cache = getattr(self, '_rem_runtime_cache', None)
    if not isinstance(cache, dict):
        cache = {}
    if 'clientes' in wanted:
        cache.pop('clientes', None)
    if 'productos' in wanted:
        cache.pop('productos', None)
    if 'remitos' in wanted:
        cache.pop('remitos', None)
    if 'ui' in wanted:
        for key in (
            '_rem_items_tree_sig',
            '_rem_entregas_tree_sig',
            '_rem_auditoria_tree_sig',
            '_rem_hist_tree_sig',
            '_rem_hist_clients_sig',
            '_rem_open_combo_sig',
            '_rem_client_combo_sig',
        ):
            try:
                setattr(self, key, None)
            except Exception:
                pass
    try:
        self._rem_runtime_cache = cache
    except Exception:
        pass


def _rem_schedule_ui_job(self, name: str, callback, delay_ms: int | None = None):
    jobs = getattr(self, '_rem_ui_jobs', None)
    if not isinstance(jobs, dict):
        jobs = {}
        try:
            self._rem_ui_jobs = jobs
        except Exception:
            pass
    prev = jobs.get(name)
    if prev:
        try:
            self.after_cancel(prev)
        except Exception:
            pass
    try:
        delay = int(delay_ms if delay_ms is not None else REM_UI_DEBOUNCE_MS)
    except Exception:
        delay = REM_UI_DEBOUNCE_MS
    delay = max(40, min(delay, 1200))

    def _runner():
        try:
            current = getattr(self, '_rem_ui_jobs', None)
            if isinstance(current, dict):
                current.pop(name, None)
        except Exception:
            pass
        try:
            callback()
        except Exception:
            pass

    try:
        jobs[name] = self.after(delay, _runner)
    except Exception:
        _runner()



def _rem_cancel_runtime_job(self, name: str):
    jobs = getattr(self, '_rem_runtime_jobs', None)
    if not isinstance(jobs, dict):
        return
    after_id = jobs.pop(name, None)
    if after_id:
        try:
            self.after_cancel(after_id)
        except Exception:
            pass



def _rem_tree_apply_rows_async(self, tree, rows: list[tuple[str, tuple]], *, job_name: str, force_sync: bool = False):
    if tree is None:
        return
    rows = list(rows or [])
    try:
        threshold = int(getattr(self, '_rem_tree_async_threshold', REM_TREE_ASYNC_THRESHOLD) or REM_TREE_ASYNC_THRESHOLD)
    except Exception:
        threshold = REM_TREE_ASYNC_THRESHOLD
    if force_sync or len(rows) <= max(60, threshold):
        _rem_cancel_runtime_job(self, job_name)
        _rem_tree_apply_rows(tree, rows)
        return
    try:
        chunk_size = int(getattr(self, '_rem_tree_chunk_size', REM_TREE_CHUNK_SIZE) or REM_TREE_CHUNK_SIZE)
    except Exception:
        chunk_size = REM_TREE_CHUNK_SIZE
    chunk_size = max(40, min(chunk_size, 400))
    jobs = getattr(self, '_rem_runtime_jobs', None)
    if not isinstance(jobs, dict):
        jobs = {}
        try:
            self._rem_runtime_jobs = jobs
        except Exception:
            pass
    _rem_cancel_runtime_job(self, job_name)
    try:
        prev_selection = tuple(str(x or '') for x in (tree.selection() or ()))
    except Exception:
        prev_selection = ()
    try:
        prev_focus = str(tree.focus() or '')
    except Exception:
        prev_focus = ''
    try:
        for iid in tree.get_children(''):
            tree.delete(iid)
    except Exception:
        pass
    target_ids = {iid for iid, _vals in rows if iid}

    def _finish():
        try:
            restore = [iid for iid in prev_selection if iid in target_ids]
            if restore:
                tree.selection_set(restore)
            elif rows:
                tree.selection_set((rows[0][0],))
        except Exception:
            pass
        try:
            if prev_focus and prev_focus in target_ids:
                tree.focus(prev_focus)
            elif rows:
                tree.focus(rows[0][0])
        except Exception:
            pass
        try:
            current = getattr(self, '_rem_runtime_jobs', None)
            if isinstance(current, dict):
                current.pop(job_name, None)
        except Exception:
            pass

    def _step(start: int = 0):
        end = min(start + chunk_size, len(rows))
        for iid, values in rows[start:end]:
            if not iid:
                continue
            try:
                tree.insert('', 'end', iid=iid, values=values)
            except Exception:
                pass
        if end >= len(rows):
            _finish()
            return
        try:
            jobs[job_name] = self.after_idle(lambda: _step(end))
        except Exception:
            _step(end)

    try:
        jobs[job_name] = self.after_idle(lambda: _step(0))
    except Exception:
        _step(0)



def _rem_listbox_apply_values_async(self, lb, values: list[str], *, job_name: str, force_sync: bool = False):
    if lb is None:
        return
    values = [str(v or '') for v in list(values or [])]
    try:
        threshold = int(getattr(self, '_rem_tree_async_threshold', REM_TREE_ASYNC_THRESHOLD) or REM_TREE_ASYNC_THRESHOLD)
    except Exception:
        threshold = REM_TREE_ASYNC_THRESHOLD
    if force_sync or len(values) <= max(80, threshold):
        _rem_cancel_runtime_job(self, job_name)
        try:
            lb.delete(0, 'end')
        except Exception:
            pass
        for label in values:
            try:
                lb.insert('end', label)
            except Exception:
                pass
        return
    jobs = getattr(self, '_rem_runtime_jobs', None)
    if not isinstance(jobs, dict):
        jobs = {}
        try:
            self._rem_runtime_jobs = jobs
        except Exception:
            pass
    _rem_cancel_runtime_job(self, job_name)
    try:
        chunk_size = int(getattr(self, '_rem_tree_chunk_size', REM_TREE_CHUNK_SIZE) or REM_TREE_CHUNK_SIZE)
    except Exception:
        chunk_size = REM_TREE_CHUNK_SIZE
    chunk_size = max(60, min(chunk_size * 2, 500))
    try:
        lb.delete(0, 'end')
    except Exception:
        pass

    def _finish():
        try:
            current = getattr(self, '_rem_runtime_jobs', None)
            if isinstance(current, dict):
                current.pop(job_name, None)
        except Exception:
            pass

    def _step(start: int = 0):
        end = min(start + chunk_size, len(values))
        for label in values[start:end]:
            try:
                lb.insert('end', label)
            except Exception:
                pass
        if end >= len(values):
            _finish()
            return
        try:
            jobs[job_name] = self.after_idle(lambda: _step(end))
        except Exception:
            _step(end)

    try:
        jobs[job_name] = self.after_idle(lambda: _step(0))
    except Exception:
        _step(0)



def _rem_productos_tab_visible(self) -> bool:
    """Devuelve si la pestaña Productos está visible en el notebook principal."""
    try:
        nb = getattr(self, 'notebook', None)
        tab = getattr(self, '_tab_productos', None)
        if nb is None or tab is None:
            # Si no se conoce la pestaña, preferimos no lanzar una actualización
            # pesada durante el cierre del remito.
            return False
        selected = nb.select()
        return bool(selected) and str(selected) == str(tab)
    except Exception:
        return False


def _rem_refresh_productos_ui_if_needed(self, force: bool = False):
    """Refresca Productos solo cuando el usuario abre esa pestaña.

    La reconstrucción del dashboard de Productos calcula alertas y valores de
    stock para toda la lista. Ejecutarla al terminar cada remito, estando en otra
    pestaña, generaba trabajo de interfaz innecesario y podía dejar Tk sin atender
    eventos durante varios segundos.
    """
    try:
        if not bool(getattr(self, '_rem_productos_ui_dirty', False)) and not force:
            return
        if not _rem_productos_tab_visible(self):
            _rem_productos_ui_dirty = True
            setattr(self, '_rem_productos_ui_dirty', _rem_productos_ui_dirty)
            return
        job = getattr(self, '_rem_productos_ui_refresh_job', None)
        if job:
            try:
                self.after_cancel(job)
            except Exception:
                pass
        def _run_refresh():
            self._rem_productos_ui_refresh_job = None
            if not _rem_productos_tab_visible(self):
                self._rem_productos_ui_dirty = True
                return
            try:
                from gv_core_services import _refresh_ui_domains
                _refresh_ui_domains(self, 'productos')
                self._rem_productos_ui_dirty = False
            except Exception as exc:
                self._rem_productos_ui_dirty = True
                _rem_diag_timing('ERROR_REFRESH_PRODUCTOS_DIFERIDO', detalle=f'{type(exc).__name__}: {exc}')
        self._rem_productos_ui_refresh_job = self.after(120, _run_refresh)
    except Exception:
        try:
            self._rem_productos_ui_dirty = True
        except Exception:
            pass


def _rem_install_productos_tab_hook(self):
    """Instala una única señal para refrescar Productos al entrar en la pestaña."""
    try:
        if bool(getattr(self, '_rem_productos_tab_hooked', False)):
            return
        nb = getattr(self, 'notebook', None)
        if nb is None:
            return
        def _on_tab_changed(_event=None):
            try:
                if _rem_productos_tab_visible(self) and bool(getattr(self, '_rem_productos_ui_dirty', False)):
                    _rem_refresh_productos_ui_if_needed(self, force=True)
            except Exception:
                pass
        nb.bind('<<NotebookTabChanged>>', _on_tab_changed, add='+')
        self._rem_productos_tab_hooked = True
    except Exception:
        pass


def _rem_schedule_cost_refresh(self, *, delay_ms: int | None = None, reason: str = ''):
    """Recalcula costos fuera del hilo Tk y publica únicamente los campos calculados.

    El diagnóstico de los pasos anteriores mostró que la preparación del remito
    tardaba apenas 0,119 s, mientras el bucle Tk se quedaba sin atender eventos
    durante varios segundos. El responsable probable era este recálculo diferido,
    que antes calculaba costos, persistía y refrescaba Productos en un único callback
    del hilo principal.
    """
    if bool(getattr(self, '_rem_background_prepare', False)):
        try:
            self._rem_needs_cost_refresh = True
        except Exception:
            pass
        return

    _rem_cancel_runtime_job(self, 'rem_cost_refresh')
    try:
        delay_ms = int(delay_ms if delay_ms is not None else REM_COST_DEFER_MS)
    except Exception:
        delay_ms = REM_COST_DEFER_MS
    delay_ms = max(80, min(delay_ms, 1200))
    jobs = getattr(self, '_rem_runtime_jobs', None)
    if not isinstance(jobs, dict):
        jobs = {}
        try:
            self._rem_runtime_jobs = jobs
        except Exception:
            pass

    def _programar_pendiente():
        try:
            if bool(getattr(self, '_rem_cost_refresh_pending', False)):
                self._rem_cost_refresh_pending = False
                _rem_schedule_cost_refresh(self, delay_ms=300, reason='pendiente_acumulado')
        except Exception:
            pass

    def _runner():
        try:
            current = getattr(self, '_rem_runtime_jobs', None)
            if isinstance(current, dict):
                current.pop('rem_cost_refresh', None)
        except Exception:
            pass

        # No recalcular mientras el guardado del remito aún está escribiendo sus
        # colecciones: evita competir por el backend y persistir snapshots cruzados.
        if bool(getattr(self, '_rem_pdf_job_active', False)) or bool(getattr(self, '_rem_preflight_running', False)):
            try:
                jobs['rem_cost_refresh'] = self.after(300, _runner)
            except Exception:
                _programar_pendiente()
            return
        if bool(getattr(self, '_rem_cost_refresh_active', False)):
            self._rem_cost_refresh_pending = True
            return

        self._rem_cost_refresh_active = True
        result_q = Queue()
        reason_txt = str(reason or 'sin_motivo')

        def _worker_calcular():
            t0 = time.perf_counter()
            try:
                # Copias aisladas en el worker: el costo de copiar colecciones grandes
                # tampoco debe recaer sobre el hilo de Tk.
                proxy = SimpleNamespace()
                for attr in ('productos', 'stock_movimientos', 'compras', 'listas'):
                    setattr(proxy, attr, copy.deepcopy(getattr(self, attr, {}) if attr != 'listas' else (getattr(self, attr, []) or [])))
                proxy._dolar_bna_venta = copy.deepcopy(getattr(self, '_dolar_bna_venta', 0) or 0)
                calc = _costos_recalcular_desde_historial(proxy)
                _rem_diag_timing('RECALCULO_COSTOS_WORKER', time.perf_counter() - t0, f"motivo={reason_txt}; productos={len((proxy.productos or {}).get('items', []) or [])}; movimientos={len((proxy.stock_movimientos or {}).get('movs', []) or [])}")
                result_q.put({'ok': True, 'productos_calculados': proxy.productos, 'calc': calc})
            except Exception as exc:
                _rem_diag_timing('ERROR_RECALCULO_COSTOS_WORKER', time.perf_counter() - t0, f'{type(exc).__name__}: {exc}')
                result_q.put({'ok': False, 'error': f'{type(exc).__name__}: {exc}', 'traceback': traceback.format_exc()})

        threading.Thread(target=_worker_calcular, name='VARITAMBO-RemitoCostos', daemon=True).start()

        def _poll_calculo():
            try:
                item = result_q.get_nowait()
            except Empty:
                try:
                    self.after(100, _poll_calculo)
                except Exception:
                    self._rem_cost_refresh_active = False
                    _programar_pendiente()
                return

            if not item.get('ok'):
                self._rem_cost_refresh_active = False
                try:
                    log_event('REMITOS', 'Error al recalcular costos en segundo plano', detalle=str(item.get('error', 'Error desconocido')) + '\n' + str(item.get('traceback', '')))
                except Exception:
                    pass
                _programar_pendiente()
                return

            # Publicar solamente los campos de costo sobre los productos actuales,
            # sin reemplazar otros datos que el usuario pudiera haber modificado.
            t_merge = time.perf_counter()
            try:
                actual = getattr(self, 'productos', {}) or {}
                nuevos = item.get('productos_calculados') or {}
                actuales_por_id = {}
                for prod in list(actual.get('items', []) or []):
                    if isinstance(prod, dict):
                        try:
                            actuales_por_id[int(prod.get('id') or 0)] = prod
                        except Exception:
                            pass
                campos = ('costo_compra', 'costo_promedio', 'costo_reposicion', 'costo_manual', 'usar_costo_manual', 'actualizado')
                for prod_nuevo in list(nuevos.get('items', []) or []):
                    if not isinstance(prod_nuevo, dict):
                        continue
                    try:
                        prod_actual = actuales_por_id.get(int(prod_nuevo.get('id') or 0))
                    except Exception:
                        prod_actual = None
                    if isinstance(prod_actual, dict):
                        for campo in campos:
                            if campo in prod_nuevo:
                                prod_actual[campo] = prod_nuevo[campo]
            except Exception as exc:
                self._rem_cost_refresh_active = False
                _rem_diag_timing('ERROR_PUBLICAR_COSTOS', detalle=f'{type(exc).__name__}: {exc}')
                _programar_pendiente()
                return
            _rem_diag_timing('PUBLICAR_COSTOS_TK', time.perf_counter() - t_merge, reason_txt)

            # Persistencia también en un worker. Se toma el estado vigente de
            # productos allí, para incluir campos no relacionados con costos.
            persist_q = Queue()
            def _worker_persistir():
                t_persist = time.perf_counter()
                try:
                    from gv_data_backend import _ensure_backend_on_app, _normalize_collection_payload, _sync_legacy_exports
                    payload = copy.deepcopy(getattr(self, 'productos', {}) or {})
                    backend = _ensure_backend_on_app(self)
                    normalized = _normalize_collection_payload('productos', payload)
                    backend.save_many({'productos': normalized})
                    try:
                        _sync_legacy_exports(self, {'productos': normalized}, str(getattr(backend, 'mode', '') or '').strip().lower())
                    except Exception:
                        pass
                    _rem_diag_timing('PERSISTIR_COSTOS_WORKER', time.perf_counter() - t_persist, reason_txt)
                    persist_q.put({'ok': True})
                except Exception as exc:
                    _rem_diag_timing('ERROR_PERSISTIR_COSTOS_WORKER', time.perf_counter() - t_persist, f'{type(exc).__name__}: {exc}')
                    persist_q.put({'ok': False, 'error': f'{type(exc).__name__}: {exc}'})

            threading.Thread(target=_worker_persistir, name='VARITAMBO-RemitoCostosSave', daemon=True).start()

            def _poll_persistencia():
                try:
                    saved = persist_q.get_nowait()
                except Empty:
                    try:
                        self.after(100, _poll_persistencia)
                    except Exception:
                        self._rem_cost_refresh_active = False
                        _programar_pendiente()
                    return
                if not saved.get('ok'):
                    try:
                        log_event('REMITOS', 'Error al persistir costos recalculados', detalle=str(saved.get('error', 'Error desconocido')))
                    except Exception:
                        pass
                # No reconstruir el dashboard completo de Productos mientras el
                # usuario está terminando un remito en otra pestaña. Esa función
                # calcula alertas/valores para toda la lista y puede bloquear Tk.
                # Marcamos la vista como pendiente y la refrescamos al entrar en
                # Productos. Los datos de productos ya están actualizados en memoria
                # y persistidos en el backend.
                t_ui = time.perf_counter()
                try:
                    self._rem_productos_ui_dirty = True
                    _rem_install_productos_tab_hook(self)
                    _rem_refresh_productos_ui_if_needed(self)
                except Exception as exc:
                    _rem_diag_timing('ERROR_REFRESH_PRODUCTOS_COSTOS', detalle=f'{type(exc).__name__}: {exc}')
                _rem_diag_timing('REFRESH_PRODUCTOS_COSTOS_UI', time.perf_counter() - t_ui, reason_txt)
                self._rem_cost_refresh_active = False
                _programar_pendiente()

            try:
                self.after(100, _poll_persistencia)
            except Exception:
                self._rem_cost_refresh_active = False
                _programar_pendiente()

        try:
            self.after(100, _poll_calculo)
        except Exception:
            self._rem_cost_refresh_active = False
            _programar_pendiente()

    try:
        jobs['rem_cost_refresh'] = self.after(delay_ms, _runner)
    except Exception:
        # Fallback sin bloquear la interfaz: arrancar directamente el runner.
        threading.Thread(target=_runner, name='VARITAMBO-RemitoCostosStart', daemon=True).start()


def _rem_main_tab_visible(self) -> bool:
    try:
        nb = getattr(self, 'notebook', None)
        frame = getattr(self, '_rem_main_tab_frame', None)
        if nb is None or frame is None:
            return False
        current = nb.select()
        return bool(current) and str(current) == str(frame)
    except Exception:
        return False



def _rem_history_tab_active(self) -> bool:
    try:
        nb = getattr(self, 'rem_nb', None)
        tab = getattr(self, '_rem_hist_tab_frame', None)
        if nb is None or tab is None:
            return False
        current = nb.select()
        return _rem_main_tab_visible(self) and bool(current) and str(current) == str(tab)
    except Exception:
        return False



def _rem_new_tab_active(self) -> bool:
    try:
        nb = getattr(self, 'rem_nb', None)
        tab = getattr(self, '_rem_new_tab_frame', None)
        if nb is None or tab is None:
            return False
        current = nb.select()
        return _rem_main_tab_visible(self) and bool(current) and str(current) == str(tab)
    except Exception:
        return False



def _rem_mark_dirty(self, *parts):
    dirty = getattr(self, '_rem_dirty_flags', None)
    if not isinstance(dirty, set):
        dirty = set()
    for part in parts:
        name = str(part or '').strip().lower()
        if name:
            dirty.add(name)
    try:
        self._rem_dirty_flags = dirty
    except Exception:
        pass
    return dirty



def _rem_consume_dirty(self, *parts) -> set[str]:
    dirty = getattr(self, '_rem_dirty_flags', None)
    if not isinstance(dirty, set):
        dirty = set()
    wanted = {str(part or '').strip().lower() for part in parts if str(part or '').strip()}
    if not wanted:
        wanted = set(dirty)
    touched = {name for name in dirty if name in wanted}
    if touched:
        dirty.difference_update(touched)
        try:
            self._rem_dirty_flags = dirty
        except Exception:
            pass
    return touched



def _rem_tree_apply_rows(tree, rows: list[tuple[str, tuple]]):
    if tree is None:
        return
    try:
        prev_selection = tuple(str(x or '') for x in (tree.selection() or ()))
    except Exception:
        prev_selection = ()
    try:
        prev_focus = str(tree.focus() or '')
    except Exception:
        prev_focus = ''
    try:
        existing = list(tree.get_children(''))
    except Exception:
        existing = []
    existing_set = set(existing)
    target_ids = [iid for iid, _vals in rows if iid]
    target_set = set(target_ids)
    for iid in existing:
        if iid not in target_set:
            try:
                tree.delete(iid)
            except Exception:
                pass
    for pos, (iid, values) in enumerate(rows):
        if not iid:
            continue
        normalized = tuple('' if v is None else str(v) for v in tuple(values or ()))
        if iid in existing_set:
            try:
                current_values = tuple('' if v is None else str(v) for v in tuple(tree.item(iid, 'values') or ()))
            except Exception:
                current_values = ()
            if current_values != normalized:
                try:
                    tree.item(iid, values=values)
                except Exception:
                    pass
            try:
                if len(existing) <= pos or existing[pos] != iid:
                    tree.move(iid, '', pos)
            except Exception:
                pass
        else:
            try:
                tree.insert('', pos, iid=iid, values=values)
            except Exception:
                pass
    try:
        restore = [iid for iid in prev_selection if iid in target_set]
        if restore:
            tree.selection_set(restore)
        elif target_ids:
            tree.selection_set((target_ids[0],))
        else:
            tree.selection_remove(tree.selection())
    except Exception:
        pass
    try:
        if prev_focus and prev_focus in target_set:
            tree.focus(prev_focus)
        elif target_ids:
            tree.focus(target_ids[0])
    except Exception:
        pass



def _rem_flush_dirty_views(self, *, force: bool = False):
    dirty = set(getattr(self, '_rem_dirty_flags', set()) or set())
    if not dirty and not force:
        return
    if force or _rem_new_tab_active(self):
        if force or ({'combo_abiertos', 'new_tab'} & dirty):
            _rem_consume_dirty(self, 'combo_abiertos', 'new_tab')
            _rem_refrescar_combo_abiertos(self)
    if force or _rem_history_tab_active(self):
        if force or ({'hist_clientes', 'hist_tree'} & dirty):
            _rem_consume_dirty(self, 'hist_clientes', 'hist_tree')
            _rem_refrescar_lista_hist_clientes(self, force=True)
            _rem_hist_refrescar(self, force=True)
        if force or ({'entregas', 'auditoria', 'lock_status'} & dirty):
            _rem_consume_dirty(self, 'entregas', 'auditoria', 'lock_status')
            _rem_refresh_entregas_tree(self, force=True)
            _rem_refresh_auditoria_tree(self, force=True)
            _rem_refresh_lock_status(self, _rem_selected_history_record(self))



def _rem_on_tab_visibility_changed(self, _event=None):
    _rem_schedule_ui_job(self, 'flush_dirty_remitos', lambda: _rem_flush_dirty_views(self), 60)


def _rem_clients_cache_get(self) -> dict:
    cache = getattr(self, '_rem_runtime_cache', None)
    if not isinstance(cache, dict):
        cache = {}
        try:
            self._rem_runtime_cache = cache
        except Exception:
            pass
    client_rows_raw = getattr(self, 'clientes', []) or []
    client_rows = list(client_rows_raw)
    sig = (id(client_rows_raw), len(client_rows))
    current = cache.get('clientes') if isinstance(cache.get('clientes'), dict) else None
    if current and current.get('sig') == sig:
        return current
    rows = [_rem_consumidor_final_row()]
    rows.extend(client_rows)
    by_key = {}
    labels = []
    label_to_key = {}
    for row in rows:
        key = _rem_cliente_key(self, row, ensure=False)
        label = _rem_cliente_display(self, row)
        if key:
            by_key[key] = row
        if label and key:
            labels.append(label)
            label_to_key[label] = key
    try:
        labels = sorted(labels, key=lambda x: x.casefold())
    except Exception:
        labels = sorted(labels)
    current = {
        'sig': sig,
        'rows': rows,
        'by_key': by_key,
        'labels': labels,
        'label_to_key': label_to_key,
    }
    cache['clientes'] = current
    return current


def _rem_products_index_get(self) -> dict:
    cache = getattr(self, '_rem_runtime_cache', None)
    if not isinstance(cache, dict):
        cache = {}
        try:
            self._rem_runtime_cache = cache
        except Exception:
            pass
    root = getattr(self, 'productos', {}) or {}
    raw_items = (root.get('items') or []) if isinstance(root, dict) else []
    items = list(raw_items)
    sig = (id(root), id(raw_items), len(items))
    current = cache.get('productos') if isinstance(cache.get('productos'), dict) else None
    if current and current.get('sig') == sig:
        return current
    by_id = {}
    by_code = {}
    by_desc = {}
    unidades = set()
    for item in items:
        if not isinstance(item, dict):
            continue
        try:
            pid = int(item.get('id') or 0)
        except Exception:
            pid = 0
        if pid > 0:
            by_id[pid] = item
        for raw in (
            item.get('codigo_interno', ''),
            item.get('codigo', ''),
            item.get('codigo_barras', ''),
        ):
            key = str(raw or '').strip().casefold()
            if key and key not in by_code:
                by_code[key] = item
        desc_key = str(item.get('descripcion', '') or '').strip().casefold()
        if desc_key and desc_key not in by_desc:
            by_desc[desc_key] = item
        unidad = str(item.get('unidad', '') or item.get('u_medida', '') or '').strip()
        if unidad:
            unidades.add(unidad)
    unidades.add('UNIDAD')
    current = {
        'sig': sig,
        'by_id': by_id,
        'by_code': by_code,
        'by_desc': by_desc,
        'unidades': sorted(unidades, key=lambda x: x.casefold()),
    }
    cache['productos'] = current
    return current


def _rem_remitos_index_get(self) -> dict:
    cache = getattr(self, '_rem_runtime_cache', None)
    if not isinstance(cache, dict):
        cache = {}
        try:
            self._rem_runtime_cache = cache
        except Exception:
            pass
    root = _rem_ensure_root(self)
    raw_items = (root.get('items') or []) if isinstance(root, dict) else []
    items = list(raw_items)
    sig = (
        id(root),
        id(raw_items),
        len(items),
        int((root.get('_meta') or {}).get('next_id', 0) or 0),
        int((root.get('_meta') or {}).get('next_num', 0) or 0),
    )
    current = cache.get('remitos') if isinstance(cache.get('remitos'), dict) else None
    if current and current.get('sig') == sig:
        return current
    by_id = {}
    open_by_token = {}
    open_combo_cache = {}
    hist_client_map = {}
    hist_rows_by_token = {}
    hist_tree_rows_by_token = {}
    hist_version_by_token = {}
    rows_sorted = list(items)
    rows_sorted.sort(key=lambda r: (str((r or {}).get('fecha_ultima_entrega', '') or (r or {}).get('fecha', '') or ''), int((r or {}).get('id', 0) or 0)), reverse=True)
    all_hist_tree_rows = []
    all_hist_version = []
    for row in rows_sorted:
        if not isinstance(row, dict):
            continue
        try:
            rid = int(row.get('id') or 0)
        except Exception:
            rid = 0
        if rid > 0:
            by_id[rid] = row
        token = _rem_record_token(row)
        if token and _rem_is_open_record(row):
            open_by_token.setdefault(token, []).append(row)
        nombre = str(row.get('cliente_nombre', '') or '').strip()
        label = nombre or 'Cliente casual'
        if str(row.get('cliente_origen', '') or '') == 'manual':
            label = f'Casual: {label}'
        hist_token = token or f"manual::{label.casefold()}"
        hist_client_map[label] = hist_token
        hist_rows_by_token.setdefault(hist_token, []).append(row)
        tree_row = (
            f'rem_{rid}',
            (
                str(row.get('numero', '') or ''),
                str(row.get('fecha_ultima_entrega', '') or row.get('fecha', '') or ''),
                str(row.get('cliente_nombre', '') or ''),
                str(row.get('modo', '') or ''),
                fmt_money_es(safe_float(row.get('total', 0.0))),
                _rem_estado_hist_display(row),
                os.path.basename(str(row.get('pdf_path', '') or '')),
            ),
        )
        all_hist_tree_rows.append(tree_row)
        all_hist_version.append((rid, str(row.get('updated_at', '') or ''), str(row.get('estado', '') or ''), bool(row.get('facturado', False))))
        hist_tree_rows_by_token.setdefault(hist_token, []).append(tree_row)
        hist_version_by_token.setdefault(hist_token, []).append((rid, str(row.get('updated_at', '') or ''), str(row.get('estado', '') or ''), bool(row.get('facturado', False))))
    for token, rows in open_by_token.items():
        rows = sorted(rows, key=lambda r: (str(r.get('updated_at', '') or ''), str(r.get('fecha_ultima_entrega', '') or r.get('fecha', '') or ''), int(r.get('id', 0) or 0)), reverse=True)
        mapping = {}
        values = []
        version = []
        for row in rows:
            label = _rem_open_display(row)
            if label in mapping:
                label = f"{label} [ID {int(row.get('id') or 0)}]"
            mapping[label] = int(row.get('id') or 0)
            values.append(label)
            version.append((int(row.get('id') or 0), str(row.get('updated_at', '') or ''), round(safe_float(row.get('total', 0.0)), 6)))
        open_combo_cache[token] = {'values': values, 'mapping': mapping, 'version': tuple(version)}
    try:
        hist_labels_sorted = sorted(hist_client_map.keys(), key=lambda x: x.casefold())
    except Exception:
        hist_labels_sorted = sorted(hist_client_map.keys())
    current = {
        'sig': sig,
        'rows_sorted': rows_sorted,
        'by_id': by_id,
        'open_by_token': open_by_token,
        'open_combo_cache': open_combo_cache,
        'hist_client_map': hist_client_map,
        'hist_labels_sorted': hist_labels_sorted,
        'hist_rows_by_token': hist_rows_by_token,
        'hist_tree_rows_all': all_hist_tree_rows,
        'hist_tree_rows_by_token': hist_tree_rows_by_token,
        'hist_version_all': tuple(all_hist_version),
        'hist_version_by_token': {k: tuple(v) for k, v in hist_version_by_token.items()},
    }
    cache['remitos'] = current
    return current


def _rem_partial_reload_for_remote_refresh(self, changed_names: list[str]) -> bool:
    changed = {str(x or '').strip() for x in list(changed_names or []) if str(x or '').strip()}
    if not changed:
        return False
    reloaded_any = False
    try:
        if 'remitos' in changed:
            loader = getattr(self, '_repo_load_remitos', None)
            if callable(loader):
                fresh = loader()
                if isinstance(fresh, dict):
                    self.remitos = fresh
                    reloaded_any = True
                    _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
                    _rem_mark_dirty(self, 'combo_abiertos', 'hist_clientes', 'hist_tree', 'entregas', 'auditoria', 'lock_status')
        if 'productos' in changed:
            loader = getattr(self, '_repo_load_productos', None)
            if callable(loader):
                fresh = loader()
                if fresh is not None:
                    self.productos = fresh
                    reloaded_any = True
                    _rem_invalidate_runtime_caches(self, 'productos', 'ui')
                    _rem_mark_dirty(self, 'combo_abiertos', 'new_tab')
        if 'stock_movimientos' in changed:
            loader = getattr(self, '_repo_load_stock_movimientos', None)
            if callable(loader):
                fresh = loader()
                if fresh is not None:
                    self.stock_movimientos = fresh
                    reloaded_any = True
                    _rem_mark_dirty(self, 'hist_tree', 'entregas', 'lock_status')
        if 'archivos_generados' in changed:
            loader = getattr(self, '_repo_load_archivos_generados', None)
            if callable(loader):
                fresh = loader()
                if fresh is not None:
                    self.archivos_generados = fresh
                    reloaded_any = True
                    _rem_mark_dirty(self, 'hist_tree')
        if reloaded_any and hasattr(self, 'rem_nb'):
            _rem_schedule_ui_job(self, 'flush_dirty_remitos', lambda: _rem_flush_dirty_views(self), 80)
    except Exception:
        return False
    return reloaded_any


def _rem_sync_delay_for_state(self) -> int:
    # V118ZZO: Remitos no debe consultar PostgreSQL cada pocos segundos si la pestaña
    # Remitos no está visible. Los logs de cierre mostraron el último estado en
    # Listas de precios justo antes del tick de sincronización de Remitos, con
    # TimeoutError. Se baja la frecuencia oculta y se reserva el polling rápido
    # solamente para edición/vista activa de Remitos.
    if _rem_form_ctx_get(self):
        return REM_SYNC_POLL_MS
    if _rem_main_tab_visible(self):
        return REM_SYNC_POLL_MS if _rem_history_tab_active(self) or _rem_new_tab_active(self) else REM_SYNC_IDLE_MS
    return REM_SYNC_HIDDEN_MS


def _rem_sync_extract_signature(markers: dict | None) -> dict[str, float]:
    markers = dict(markers or {})
    out: dict[str, float] = {}
    for name in ('remitos', 'stock_movimientos', 'productos', 'archivos_generados'):
        marker = dict(markers.get(name) or {})
        try:
            out[name] = float(marker.get('epoch') or 0.0)
        except Exception:
            out[name] = 0.0
    return out


def _rem_sync_relevant_changes(before: dict | None, after: dict | None) -> list[str]:
    before = dict(before or {})
    after = dict(after or {})
    ordered: list[str] = []
    for name in ('remitos', 'stock_movimientos', 'productos', 'archivos_generados'):
        try:
            prev = float(before.get(name) or 0.0)
        except Exception:
            prev = 0.0
        try:
            curr = float(after.get(name) or 0.0)
        except Exception:
            curr = 0.0
        if abs(curr - prev) > 0.000001:
            ordered.append(name)
    return ordered


def _rem_sync_schedule(self, delay_ms: int | None = None):
    after_id = getattr(self, '_rem_sync_after_id', None)
    if after_id:
        try:
            self.after_cancel(after_id)
        except Exception:
            pass
    try:
        delay_ms = int(delay_ms or REM_SYNC_POLL_MS)
    except Exception:
        delay_ms = REM_SYNC_POLL_MS
    # V118ZZO: antes se limitaba a 12s, incluso estando Remitos oculto. Eso hacía
    # que Remitos consultara marcadores remotos mientras el usuario trabajaba en
    # otras pestañas. Permitimos pausas más largas y backoff por conexión.
    try:
        now = time.time()
        pausa_hasta = float(getattr(self, '_rem_sync_pause_until_v118zzo', 0.0) or 0.0)
        if pausa_hasta and now < pausa_hasta:
            delay_ms = max(delay_ms, int((pausa_hasta - now) * 1000))
    except Exception:
        pass
    delay_ms = max(900, min(delay_ms, 180000))
    try:
        self._rem_sync_after_id = self.after(delay_ms, lambda: _rem_sync_tick(self))
    except Exception:
        self._rem_sync_after_id = None
    return delay_ms


def _rem_sync_init(self):
    if bool(getattr(self, '_rem_sync_bootstrapped', False)):
        return
    self._rem_sync_bootstrapped = True
    self._rem_sync_after_id = None
    self._rem_sync_last_signature = {}
    self._rem_sync_pending_signature = {}
    self._rem_sync_last_error = ''
    _rem_sync_schedule(self, delay_ms=2200)


def _rem_sync_can_probe(self) -> tuple[bool, str]:
    backend = getattr(self, 'data_backend', None)
    mode = str(getattr(backend, 'mode', getattr(getattr(backend, 'config', None), 'mode', '')) or '').strip().lower()
    if mode != 'postgres':
        return False, 'Backend no PostgreSQL'
    try:
        pausa_hasta = float(getattr(self, '_rem_sync_pause_until_v118zzo', 0.0) or 0.0)
        if pausa_hasta and time.time() < pausa_hasta:
            return False, 'Sincronización de remitos pausada por timeout previo'
    except Exception:
        pass
    # V118ZZO: no consultar DB para Remitos cuando el usuario está en otra pestaña.
    # Si hay un remito abierto en edición se permite sincronizar, porque puede haber
    # bloqueo/estado a validar.
    if not _rem_form_ctx_get(self) and not _rem_main_tab_visible(self):
        return False, 'Remitos oculto; sincronización diferida'
    if bool(getattr(self, '_pro13b_auto_refresh_in_progress', False)):
        return False, 'Hay un refresco general en curso'
    if bool(getattr(self, '_pro13c_remote_in_progress', False)):
        return False, 'Hay una detección remota general en curso'
    fn = getattr(self, '_data_backend_remote_update_markers', None)
    if not callable(fn):
        return False, 'No está disponible la lectura de marcadores remotos'
    return True, 'OK'



def _rem_sync_apply_remote_refresh(self, changed_names: list[str], new_signature: dict[str, float]):
    changed_names = [str(x).strip() for x in list(changed_names or []) if str(x).strip()]
    if not changed_names:
        self._rem_sync_last_signature = dict(new_signature or {})
        self._rem_sync_pending_signature = {}
        return False
    has_form_ctx = bool(_rem_form_ctx_get(self))
    if has_form_ctx:
        self._rem_sync_pending_signature = dict(new_signature or {})
        return False
    applied = False
    if set(changed_names).issubset({'remitos', 'stock_movimientos', 'productos', 'archivos_generados'}):
        applied = _rem_partial_reload_for_remote_refresh(self, changed_names)
    if not applied:
        reloader = getattr(self, '_data_backend_reload_app_data', None)
        if callable(reloader):
            try:
                reloader(changed_names=changed_names)
            except TypeError:
                reloader()
        else:
            backend = getattr(self, 'data_backend', None)
            if backend is not None and hasattr(backend, 'reload_app_data'):
                try:
                    backend.reload_app_data(self, changed_names=changed_names)
                except TypeError:
                    backend.reload_app_data(self)
        _rem_invalidate_runtime_caches(self, 'clientes', 'productos', 'remitos', 'ui')
    self._rem_sync_last_signature = dict(new_signature or {})
    self._rem_sync_pending_signature = {}
    try:
        self._rem_sync_last_error = ''
    except Exception:
        pass
    return True




def _rem_sync_tick(self):
    self._rem_sync_after_id = None
    can_probe, reason = _rem_sync_can_probe(self)
    if not can_probe:
        try:
            self._rem_sync_last_reason = str(reason or '')
        except Exception:
            pass
        _rem_sync_schedule(self, delay_ms=_rem_sync_delay_for_state(self))
        return
    try:
        try:
            self._rem_sync_last_reason = 'consultando_marcadores'
        except Exception:
            pass
        probe = self._data_backend_remote_update_markers()
        if not bool((probe or {}).get('ok')):
            msg = str((probe or {}).get('message') or 'No se pudieron leer marcadores remotos.')
            self._rem_sync_last_error = msg
            low = msg.lower()
            if any(x in low for x in ('timeout', 'timed out', 'connection timeout', 'could not connect', 'connection refused', 'network')):
                try:
                    self._rem_sync_pause_until_v118zzo = time.time() + 120.0
                except Exception:
                    pass
            _rem_sync_schedule(self, delay_ms=_rem_sync_delay_for_state(self))
            return
        new_signature = _rem_sync_extract_signature((probe or {}).get('markers') or {})
        last_signature = dict(getattr(self, '_rem_sync_last_signature', {}) or {})
        pending_signature = dict(getattr(self, '_rem_sync_pending_signature', {}) or {})
        if not last_signature:
            self._rem_sync_last_signature = dict(new_signature)
            self._rem_sync_pending_signature = {}
            _rem_sync_schedule(self, delay_ms=_rem_sync_delay_for_state(self))
            return
        if pending_signature:
            changed_pending = _rem_sync_relevant_changes(last_signature, pending_signature)
            if changed_pending and not _rem_form_ctx_get(self):
                _rem_sync_apply_remote_refresh(self, changed_pending, pending_signature)
                last_signature = dict(getattr(self, '_rem_sync_last_signature', {}) or pending_signature)
        changed = _rem_sync_relevant_changes(last_signature, new_signature)
        if changed:
            _rem_sync_apply_remote_refresh(self, changed, new_signature)
    except Exception as exc:
        try:
            msg = f'{type(exc).__name__}: {exc}'
            self._rem_sync_last_error = msg
            if any(x in msg.lower() for x in ('timeout', 'timed out', 'connection timeout', 'could not connect', 'connection refused', 'network')):
                self._rem_sync_pause_until_v118zzo = time.time() + 120.0
        except Exception:
            pass
    finally:
        _rem_sync_schedule(self, delay_ms=_rem_sync_delay_for_state(self))



def _rem_owner_id(self) -> str:
    try:
        fn = getattr(self, '_pro12d_owner_id', None)
        if callable(fn):
            value = str(fn() or '').strip()
            if value:
                return value
    except Exception:
        pass
    try:
        value = str(getattr(self, '_pro11d_app_instance_id', '') or '').strip()
        if value:
            return value
    except Exception:
        pass
    return f'app-{os.getpid()}-{id(self)}'


def _rem_actor(self, scope: str = 'REMITOS') -> dict:
    try:
        from gv_core_concurrency import build_actor
        return build_actor(getattr(self, 'usuario_actual', None), app_instance_id=_rem_owner_id(self), scope=scope)
    except Exception:
        return {
            'owner_id': _rem_owner_id(self),
            'app_instance_id': _rem_owner_id(self),
            'usuario': _rem_current_user_name(self),
            'scope': str(scope or 'REMITOS'),
        }


def _rem_lock_name(rem_id: int) -> str:
    try:
        rem_id = int(rem_id or 0)
    except Exception:
        rem_id = 0
    return f'remito_edit_{rem_id or 0}'


def _rem_revision_token(row: dict | None) -> str:
    row = row if isinstance(row, dict) else {}
    payload = {
        'id': int(row.get('id') or 0),
        'updated_at': str(row.get('updated_at', '') or ''),
        'estado': str(row.get('estado', '') or ''),
        'facturado': bool(row.get('facturado', False)),
        'items': list(row.get('items') or []),
        'stock_mov_ids': list(row.get('stock_mov_ids') or []),
        'ctacte_item_ids': list(row.get('ctacte_item_ids') or []),
        'entregas_historial': list(row.get('entregas_historial') or []),
        'facturas_vinculadas': list(row.get('facturas_vinculadas') or []),
        'total': safe_float(row.get('total', 0.0)),
    }
    try:
        raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str)
    except Exception:
        raw = str(payload)
    return hashlib.sha1(raw.encode('utf-8', errors='ignore')).hexdigest()


def _rem_lock_age_seconds(lock_meta: dict | None) -> float:
    lock_meta = dict(lock_meta or {})
    stamp = str(lock_meta.get('last_seen') or lock_meta.get('acquired_at') or '').strip()
    if not stamp:
        return 10 ** 9
    try:
        dt = datetime.fromisoformat(stamp)
        return max(0.0, (datetime.now() - dt).total_seconds())
    except Exception:
        return 10 ** 9


def _rem_lock_is_active(lock_meta: dict | None, *, stale_seconds: int = REM_LOCK_STALE_SECONDS) -> bool:
    lock_meta = dict(lock_meta or {})
    owner_id = str(lock_meta.get('owner_id') or '').strip()
    if not owner_id:
        return False
    return _rem_lock_age_seconds(lock_meta) <= max(60, int(stale_seconds or REM_LOCK_STALE_SECONDS))


def _rem_lock_holder_text(lock_meta: dict | None) -> str:
    lock_meta = dict(lock_meta or {})
    who = str(lock_meta.get('usuario') or lock_meta.get('nombre') or lock_meta.get('owner_id') or '').strip() or 'otra instancia'
    host = str(lock_meta.get('host') or '').strip()
    detail = str(lock_meta.get('detail') or '').strip()
    parts = [f'Titular: {who}']
    if host:
        parts.append(f'Equipo: {host}')
    if detail:
        parts.append(f'Detalle: {detail}')
    return '\n'.join(parts)



def _rem_current_host() -> str:
    try:
        import socket
        return str(socket.gethostname() or '').strip()
    except Exception:
        return ''


def _rem_meta_same_user_host(self, lock_meta: dict | None) -> bool:
    lock_meta = dict(lock_meta or {})
    user_meta = str(lock_meta.get('usuario') or lock_meta.get('nombre') or '').strip().casefold()
    user_cur = str(_rem_current_user_name(self) or '').strip().casefold()
    if not user_meta or not user_cur or user_meta != user_cur:
        return False
    host_meta = str(lock_meta.get('host') or '').strip().casefold()
    host_cur = _rem_current_host().casefold()
    if host_meta and host_cur and host_meta != host_cur:
        return False
    return True


def _rem_pid_is_running_same_pc(pid_value: object) -> bool:
    try:
        pid = int(pid_value or 0)
    except Exception:
        pid = 0
    if pid <= 0:
        return False
    try:
        if pid == os.getpid():
            return True
        # En Windows y Linux, os.kill(pid, 0) no mata el proceso: solo comprueba existencia/permisos.
        os.kill(pid, 0)
        return True
    except Exception:
        return False


def _rem_holder_has_active_session(lock_meta: dict | None) -> bool:
    lock_meta = dict(lock_meta or {})
    holder_owner = str(lock_meta.get('owner_id') or lock_meta.get('app_instance_id') or '').strip()
    if not holder_owner:
        return False
    try:
        from gv_core_concurrency import list_sessions, DEFAULT_SESSION_TTL
        for sess in list_sessions(ttl_seconds=max(60, int(DEFAULT_SESSION_TTL))):
            if str((sess or {}).get('owner_id') or '').strip() == holder_owner:
                return True
    except Exception:
        pass
    return False


def _rem_lock_can_recover_as_own_stale(self, lock_meta: dict | None) -> bool:
    lock_meta = dict(lock_meta or {})
    holder_owner = str(lock_meta.get('owner_id') or lock_meta.get('app_instance_id') or '').strip()
    if not holder_owner or holder_owner == _rem_owner_id(self):
        return False
    if not _rem_meta_same_user_host(self, lock_meta):
        return False
    if _rem_holder_has_active_session(lock_meta):
        return False
    # Si el bloqueo local trae PID y ese proceso sigue vivo en esta PC, no lo pisamos.
    if _rem_pid_is_running_same_pc(lock_meta.get('pid')):
        return False
    return True


def _rem_try_recover_stale_lock(self, rem_id: int, lock_meta: dict | None, *, detail: str = '') -> bool:
    if not _rem_lock_can_recover_as_own_stale(self, lock_meta):
        return False
    try:
        from gv_core_concurrency import release_lock
        ok = release_lock(_rem_lock_name(int(rem_id or 0)), str((lock_meta or {}).get('owner_id') or ''))
    except Exception:
        ok = False
    try:
        _rem_register_audit(
            self,
            'REMITO_BLOQUEO_FANTASMA_RECUPERADO',
            row=_rem_find_live_row_ref(self, rem_id) or {},
            detalle=f"Bloqueo fantasma recuperado para remito {rem_id}. Detalle={detail or ''}",
            resultado='OK',
            extra={'holder': dict(lock_meta or {})},
        )
    except Exception:
        pass
    return bool(ok)



def _rem_lock_status_text(self, row: dict | None) -> str:
    row = row if isinstance(row, dict) else {}
    lock_meta = dict(row.get('edit_lock') or {})
    numero = str(row.get('numero', '') or '').strip()
    if not row:
        return 'Estado de edición: sin remito seleccionado.'
    if not _rem_is_open_record(row):
        return f"Estado de edición: remito {numero or '-'} cerrado."
    if not _rem_lock_is_active(lock_meta):
        return f"Estado de edición: remito {numero or '-'} disponible."
    owner_id = str(lock_meta.get('owner_id') or '').strip()
    if owner_id and owner_id == _rem_owner_id(self):
        return f"Estado de edición: remito {numero or '-'} tomado por esta PC."
    return 'Estado de edición: ' + _rem_lock_holder_text(lock_meta).replace('\n', ' | ')


def _rem_refresh_lock_status(self, row: dict | None = None):
    if row is None:
        try:
            label = str(getattr(self, 'rem_abierto_sel_var', tk.StringVar()).get() or '').strip()
            rid = int((getattr(self, '_rem_open_map', {}) or {}).get(label) or 0)
        except Exception:
            rid = 0
        row = _rem_find_record_by_id(self, rid, refresh=True) if rid else None
    try:
        self.rem_lock_info_var.set(_rem_lock_status_text(self, row))
    except Exception:
        pass


def _rem_format_audit_stamp(stamp: str) -> tuple[str, str]:
    stamp = str(stamp or '').strip()
    if not stamp:
        return '', ''
    try:
        dt = datetime.fromisoformat(stamp)
        return dt.strftime('%d/%m/%Y'), dt.strftime('%H:%M:%S')
    except Exception:
        return stamp[:10], stamp[11:19] if len(stamp) >= 19 else ''



def _rem_refresh_auditoria_tree(self, force: bool = False):
    tree = getattr(self, 'rem_auditoria_tree', None)
    if tree is None:
        return
    if not force and not _rem_history_tab_active(self):
        _rem_mark_dirty(self, 'auditoria')
        return
    row = _rem_selected_history_record(self)
    numero = str((row or {}).get('numero', '') or '').strip()
    cliente = str((row or {}).get('cliente_nombre', '') or '').strip()
    try:
        if numero:
            self.rem_auditoria_info_var.set(f"Auditoría: {numero} | {cliente or 'Cliente'}")
        else:
            self.rem_auditoria_info_var.set('Seleccioná un remito para ver su auditoría.')
    except Exception:
        pass
    if not isinstance(row, dict):
        sig = (0, '')
        if getattr(self, '_rem_auditoria_tree_sig', None) == sig:
            return
        try:
            self._rem_auditoria_tree_sig = sig
        except Exception:
            pass
        _rem_tree_apply_rows_async(self, tree, [], job_name='rem_auditoria_render', force_sync=True)
        return
    audit_rows = [it for it in list(row.get('auditoria_remito') or []) if isinstance(it, dict)]
    audit_rows.sort(key=lambda it: str(it.get('timestamp', '') or ''), reverse=True)
    first_ts = str((audit_rows[0] or {}).get('timestamp', '') or '') if audit_rows else ''
    last_ts = str((audit_rows[-1] or {}).get('timestamp', '') or '') if audit_rows else ''
    sig = (int(row.get('id') or 0), str(row.get('updated_at', '') or ''), len(audit_rows), first_ts, last_ts)
    if getattr(self, '_rem_auditoria_tree_sig', None) == sig:
        return
    try:
        self._rem_auditoria_tree_sig = sig
    except Exception:
        pass
    rows = []
    for item in audit_rows:
        fecha, hora = _rem_format_audit_stamp(str(item.get('timestamp', '') or ''))
        iid = f"aud_{int(item.get('id') or 0)}"
        rows.append((iid, (
            fecha,
            hora,
            str(item.get('usuario', '') or ''),
            str(item.get('resultado', '') or ''),
            str(item.get('accion', '') or ''),
            str(item.get('detalle', '') or ''),
        )))
    _rem_tree_apply_rows_async(self, tree, rows, job_name='rem_auditoria_render')



def _rem_hist_on_select_row(self, _event=None):
    _rem_mark_dirty(self, 'entregas', 'auditoria', 'lock_status')
    _rem_schedule_ui_job(self, 'hist_detalle_select', lambda: _rem_flush_dirty_views(self), 40)



def _rem_find_live_row_ref(self, rem_id: int) -> dict | None:
    try:
        rem_id = int(rem_id or 0)
    except Exception:
        rem_id = 0
    if rem_id <= 0:
        return None
    return (_rem_remitos_index_get(self).get('by_id') or {}).get(rem_id)




def _rem_reload_root_from_repo(self) -> dict:
    loader = getattr(self, '_repo_load_remitos', None)
    if callable(loader):
        try:
            fresh = loader()
            if isinstance(fresh, dict):
                self.remitos = fresh
                try:
                    if _rem_repair_open_records_from_stock_movs(self):
                        _rem_strip_runtime_caches_from_remitos_root(self.remitos)
                        _persist_payloads(self, {'remitos': self.remitos})
                except Exception as repair_exc:
                    try:
                        log_exception('REMITOS', 'REMITOS_REPARAR_ITEMS_STOCK_REAL', repair_exc)
                    except Exception:
                        pass
                _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
                return _rem_ensure_root(self)
        except Exception:
            pass
    return _rem_ensure_root(self)




def _rem_sync_persistent_lock(self, row: dict | None, *, acquire: bool, detail: str = '', silent: bool = False) -> tuple[bool, dict]:
    if not isinstance(row, dict):
        return False, {}
    rem_id = int(row.get('id') or 0)
    if rem_id <= 0:
        return False, {}
    owner_id = _rem_owner_id(self)
    actor = _rem_actor(self, scope='REMITOS_EDIT')
    actor['detail'] = str(detail or row.get('numero') or rem_id)
    remitos_snapshot = _snapshot_attr(self, 'remitos')
    try:
        _rem_reload_root_from_repo(self)
        live_row = _rem_find_live_row_ref(self, rem_id)
        if not isinstance(live_row, dict):
            return False, {}
        current = dict(live_row.get('edit_lock') or {})
        if acquire:
            if _rem_lock_is_active(current) and str(current.get('owner_id') or '').strip() not in ('', owner_id):
                holder = dict(current)
                if _rem_lock_can_recover_as_own_stale(self, holder):
                    try:
                        _rem_register_audit(
                            self,
                            'REMITO_BLOQUEO_PERSISTENTE_FANTASMA_RECUPERADO',
                            row=live_row,
                            detalle=f"Lock persistente fantasma recuperado para {live_row.get('numero', '')}",
                            resultado='OK',
                            extra={'holder': holder, 'detail': detail},
                        )
                    except Exception:
                        pass
                    current = {}
                else:
                    if not silent:
                        messagebox.showwarning('Remitos', 'Este remito está siendo editado desde otra PC o instancia.\n\n' + _rem_lock_holder_text(holder))
                    _rem_register_audit(
                        self,
                        'REMITO_BLOQUEO_DENEGADO',
                        row=live_row,
                        detalle=f"Lock persistente denegado para {live_row.get('numero', '')}",
                        resultado='DENEGADO',
                        extra={'holder': holder, 'detail': detail},
                    )
                    return False, holder
            now_iso = datetime.now().isoformat(timespec='seconds')
            lock_meta = {
                'owner_id': owner_id,
                'app_instance_id': str(actor.get('app_instance_id') or owner_id),
                'usuario': str(actor.get('usuario') or actor.get('nombre') or '').strip(),
                'nombre': str(actor.get('nombre') or '').strip(),
                'host': str(actor.get('host') or '').strip(),
                'scope': str(actor.get('scope') or 'REMITOS_EDIT').strip(),
                'detail': str(detail or live_row.get('numero') or rem_id),
                'acquired_at': str(current.get('acquired_at') or now_iso),
                'last_seen': now_iso,
            }
            live_row['edit_lock'] = lock_meta
            _rem_persist_payloads(self, {'remitos': self.remitos})
            _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
            row['edit_lock'] = copy.deepcopy(lock_meta)
            return True, lock_meta
        if not current:
            return True, {}
        if str(current.get('owner_id') or '').strip() not in ('', owner_id):
            return False, current
        live_row['edit_lock'] = {}
        row['edit_lock'] = {}
        _rem_persist_payloads(self, {'remitos': self.remitos})
        _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
        return True, {}
    except Exception:
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        return False, {'error': traceback.format_exc()}




def _rem_form_ctx_get(self) -> dict:
    try:
        ctx = getattr(self, '_rem_form_ctx', None)
        return dict(ctx or {}) if isinstance(ctx, dict) else {}
    except Exception:
        return {}


def _rem_set_form_ctx(self, row: dict | None, lock_meta: dict | None = None):
    if not isinstance(row, dict):
        try:
            self._rem_form_ctx = {}
        except Exception:
            pass
        return
    ctx = {
        'remito_id': int(row.get('id') or 0),
        'numero': str(row.get('numero', '') or ''),
        'revision': _rem_revision_token(row),
        'updated_at': str(row.get('updated_at', '') or ''),
        'lock_name': _rem_lock_name(int(row.get('id') or 0)),
        'lock_owner_id': str((lock_meta or {}).get('owner_id') or _rem_owner_id(self)),
        'lock_meta': copy.deepcopy(lock_meta or {}),
    }
    try:
        self._rem_form_ctx = ctx
    except Exception:
        pass


def _rem_release_form_lock(self):
    ctx = _rem_form_ctx_get(self)
    rem_id = int(ctx.get('remito_id') or 0) if str(ctx.get('remito_id', '') or '').strip() else 0
    lock_name = str(ctx.get('lock_name', '') or '').strip()
    owner_id = str(ctx.get('lock_owner_id', '') or _rem_owner_id(self)).strip()
    if rem_id > 0:
        try:
            row = _rem_find_live_row_ref(self, rem_id)
            if isinstance(row, dict):
                _rem_sync_persistent_lock(self, row, acquire=False, silent=True)
        except Exception:
            pass
    if lock_name and owner_id:
        try:
            from gv_core_concurrency import release_lock
            release_lock(lock_name, owner_id)
        except Exception:
            pass
    try:
        self._rem_form_ctx = {}
    except Exception:
        pass


def _rem_acquire_row_lock(self, row: dict | None, *, detail: str = '') -> tuple[bool, dict]:
    if not isinstance(row, dict):
        return False, {}
    rem_id = int(row.get('id') or 0)
    if rem_id <= 0:
        return False, {}
    try:
        from gv_core_concurrency import acquire_lock, DEFAULT_UI_LOCK_STALE
        ok, meta = acquire_lock(
            _rem_lock_name(rem_id),
            _rem_actor(self, scope='REMITOS'),
            timeout_seconds=0.0,
            stale_seconds=max(300, int(DEFAULT_UI_LOCK_STALE)),
            detail=str(detail or row.get('numero') or rem_id),
        )
    except Exception as exc:
        return False, {'error': str(exc)}
    if not ok:
        holder = dict(meta or {})
        if _rem_try_recover_stale_lock(self, rem_id, holder, detail=detail):
            try:
                from gv_core_concurrency import acquire_lock, DEFAULT_UI_LOCK_STALE
                ok, meta = acquire_lock(
                    _rem_lock_name(rem_id),
                    _rem_actor(self, scope='REMITOS'),
                    timeout_seconds=0.0,
                    stale_seconds=max(300, int(DEFAULT_UI_LOCK_STALE)),
                    detail=str(detail or row.get('numero') or rem_id),
                )
            except Exception as exc:
                return False, {'error': str(exc)}
            if ok:
                holder = {}
        if not ok:
            holder = dict(meta or holder or {})
            who = str(holder.get('usuario') or holder.get('nombre') or holder.get('owner_id') or '').strip() or 'otra instancia'
            host = str(holder.get('host') or '').strip()
            detail_txt = str(holder.get('detail') or '').strip()
            extra_txt = f'\nEquipo: {host}' if host else ''
            if detail_txt:
                extra_txt += f'\nDetalle: {detail_txt}'
            messagebox.showwarning('Remitos', f'Este remito está siendo editado desde otra instancia.\n\nTitular: {who}{extra_txt}')
            _rem_register_audit(
                self,
                'REMITO_BLOQUEO_DENEGADO',
                row=row,
                detalle=f"Lock local denegado para {row.get('numero', '')} | Holder={who}",
                resultado='DENEGADO',
                extra={'holder': holder, 'detail': detail},
            )
            return False, holder
    ok_persist, persist_meta = _rem_sync_persistent_lock(self, row, acquire=True, detail=detail)
    if not ok_persist:
        try:
            from gv_core_concurrency import release_lock
            release_lock(_rem_lock_name(rem_id), _rem_owner_id(self))
        except Exception:
            pass
        return False, dict(persist_meta or {})
    out = dict(meta or {})
    out['persistent_lock'] = dict(persist_meta or {})
    return True, out


def _rem_validate_bound_row(self, row: dict | None, *, require_lock: bool = False, refresh: bool = True):
    if not isinstance(row, dict):
        raise ValueError('El remito seleccionado ya no existe.')
    try:
        fresh_row = _rem_find_record_by_id(self, int(row.get('id') or 0), refresh=refresh)
        if isinstance(fresh_row, dict):
            row = fresh_row
    except Exception:
        pass
    ctx = _rem_form_ctx_get(self)
    if not ctx:
        if require_lock:
            raise ValueError('Volvé a abrir el remito antes de guardarlo. La sesión de edición ya no está activa.')
        return
    try:
        ctx_id = int(ctx.get('remito_id') or 0)
    except Exception:
        ctx_id = 0
    row_id = int(row.get('id') or 0)
    if ctx_id and row_id and ctx_id != row_id:
        raise ValueError('El formulario ya está vinculado a otro remito. Cerralo y volvé a abrir el remito correcto.')
    row_revision = _rem_revision_token(row)
    if str(ctx.get('revision', '') or '') and row_revision != str(ctx.get('revision', '') or ''):
        _rem_register_audit(
            self,
            'REMITO_CONFLICTO_VERSION',
            row=row,
            detalle=f"Conflicto de versión en {row.get('numero', '')}",
            resultado='DENEGADO',
            extra={'ctx': ctx, 'current_revision': row_revision},
        )
        raise ValueError('Este remito cambió en otra PC o instancia desde que lo abriste.\n\nCerralo, volvé a cargarlo y revisá los últimos cambios antes de continuar.')
    if require_lock:
        lock_name = str(ctx.get('lock_name', '') or '').strip()
        owner_id = str(ctx.get('lock_owner_id', '') or '').strip()
        if not lock_name or not owner_id:
            raise ValueError('No hay bloqueo activo de edición para este remito. Volvé a abrirlo antes de continuar.')
        persistent_lock = dict(row.get('edit_lock') or {})
        if _rem_lock_is_active(persistent_lock) and str(persistent_lock.get('owner_id') or '').strip() not in ('', owner_id):
            raise ValueError('Este remito está en edición en otra PC o instancia.\n\n' + _rem_lock_holder_text(persistent_lock))


def _rem_append_row_audit(row: dict | None, accion: str, *, actor: dict | None = None, detalle: str = '', resultado: str = 'OK', extra: dict | None = None):
    if not isinstance(row, dict):
        return
    hist = [copy.deepcopy(it) for it in list(row.get('auditoria_remito') or []) if isinstance(it, dict)]
    next_id = 1
    for item in hist:
        try:
            next_id = max(next_id, int(item.get('id') or 0) + 1)
        except Exception:
            continue
    actor = dict(actor or {})
    stamp = datetime.now().isoformat(timespec='seconds')
    hist.append({
        'id': next_id,
        'timestamp': stamp,
        'accion': str(accion or '').strip().upper(),
        'resultado': str(resultado or 'OK').strip().upper() or 'OK',
        'usuario': str(actor.get('usuario') or actor.get('nombre') or '').strip(),
        'owner_id': str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip(),
        'host': str(actor.get('host') or '').strip(),
        'detalle': str(detalle or '').strip(),
        'extra': copy.deepcopy(extra or {}),
    })
    row['auditoria_remito'] = hist[-200:]


def _rem_register_audit(self, accion: str, *, row: dict | None = None, detalle: str = '', resultado: str = 'OK', extra: dict | None = None):
    actor = _rem_actor(self, scope='REMITOS_AUDIT')
    if isinstance(row, dict):
        _rem_append_row_audit(row, accion, actor=actor, detalle=detalle, resultado=resultado, extra=extra)
    try:
        fn = getattr(self, '_pro11c_registrar_auditoria', None)
        if callable(fn):
            payload_extra = {'numero': str((row or {}).get('numero', '') or ''), 'estado': str((row or {}).get('estado', '') or '')}
            payload_extra.update(dict(extra or {}))
            fn(
                str(accion or '').strip().upper(),
                'REMITOS',
                detalle=detalle,
                entidad='REMITO',
                entidad_id=int((row or {}).get('id', 0) or 0) if isinstance(row, dict) else None,
                resultado=str(resultado or 'OK').strip().upper() or 'OK',
                extra=payload_extra,
                actor=actor,
            )
    except Exception:
        pass


# ===== Helpers =====

def _rem_consumidor_final_row() -> dict:
    return {
        '_rem_special': 'consumidor_final',
        'nombre': 'CONSUMIDOR FINAL',
        'cuit': '',
        'telefono': '',
        'direccion': '',
        'email': '',
        '_uid': REM_CONSUMIDOR_FINAL_KEY,
    }



def _rem_all_client_rows(self) -> list[dict]:
    return list((_rem_clients_cache_get(self).get('rows') or []))




def _rem_find_producto_by_id(self, producto_id: int):
    try:
        pid = int(producto_id or 0)
    except Exception:
        pid = 0
    if pid <= 0:
        return None
    return (_rem_products_index_get(self).get('by_id') or {}).get(pid)




def _rem_catalogo_unidades(self) -> list[str]:
    try:
        return list((_rem_products_index_get(self).get('unidades') or ['UNIDAD']))
    except Exception:
        return ['UNIDAD']



def _rem_producto_unidad(producto: dict | None, default: str = 'UNIDAD') -> str:
    if not isinstance(producto, dict):
        return str(default or 'UNIDAD').strip() or 'UNIDAD'
    unidad = str(producto.get('unidad', '') or producto.get('u_medida', '') or default or 'UNIDAD').strip()
    return unidad or 'UNIDAD'


def _rem_strip_runtime_item_fields(row: dict | None) -> dict:
    clean = copy.deepcopy(row if isinstance(row, dict) else {})
    for key in ('_saved', '_pending_qty', '_saved_qty_original', '_source_index', '_runtime_display_items_cache', '_runtime_entregas_cache'):
        clean.pop(key, None)
    return clean


def _rem_item_sig_for_edit(row: dict | None) -> tuple:
    row = row if isinstance(row, dict) else {}
    return (
        int(row.get('producto_id') or 0),
        str(row.get('codigo', '') or '').strip().casefold(),
        str(row.get('descripcion', '') or '').strip(),
        str(row.get('unidad', '') or '').strip().casefold(),
        round(abs(safe_float(row.get('cantidad', 0.0))), 6),
        round(safe_float(row.get('precio_unit', 0.0)), 6),
        round(safe_float(row.get('iva_pct', 0.0)), 6),
    )


def _rem_saved_items_changed(open_record: dict | None, items_ui: list[dict] | None) -> bool:
    if not isinstance(open_record, dict):
        return False
    original_items = [x for x in list(open_record.get('items') or []) if isinstance(x, dict)]
    current_saved_by_source = {}
    current_saved_without_source = []
    for row in list(items_ui or []):
        if not isinstance(row, dict) or not bool(row.get('_saved', False)):
            continue
        try:
            src_idx = int(row.get('_source_index'))
        except Exception:
            src_idx = -1
        if 0 <= src_idx < len(original_items):
            current_saved_by_source[src_idx] = row
        else:
            current_saved_without_source.append(row)
    if current_saved_without_source:
        return True
    if len(current_saved_by_source) != len(original_items):
        return True
    for idx, original in enumerate(original_items):
        current = current_saved_by_source.get(idx)
        if current is None:
            return True
        if _rem_item_sig_for_edit(original) != _rem_item_sig_for_edit(current):
            return True
    return False


def _rem_revert_stock_for_rebuild(self, row: dict | None) -> set[int]:
    afectados = set()
    if not isinstance(row, dict):
        return afectados
    stock_root = _stock_ensure_root(self)
    movs = list(stock_root.get('movs') or [])
    stock_ids = {int(x) for x in list(row.get('stock_mov_ids') or []) if int(x or 0) > 0}
    if stock_ids:
        for mv in movs:
            try:
                if int(mv.get('id') or 0) in stock_ids:
                    pid = int(mv.get('producto_id') or 0)
                    if pid > 0:
                        afectados.add(pid)
            except Exception:
                continue
        stock_root['movs'] = [mv for mv in movs if int(mv.get('id') or 0) not in stock_ids]
    for it in list(row.get('items') or []):
        try:
            pid = int(it.get('producto_id') or 0)
            if pid > 0:
                afectados.add(pid)
        except Exception:
            pass
    row['stock_revertido'] = True
    row['stock_mov_ids'] = []
    return afectados


def _rem_prepare_display_items_from_record(row: dict | None) -> list[dict]:
    row = row if isinstance(row, dict) else {}
    items_for_sig = list(row.get('items') or [])
    sig = (
        str(row.get('updated_at', '') or ''),
        len(items_for_sig),
        round(safe_float(row.get('total', 0.0)), 6),
        tuple(_rem_item_sig_for_edit(it) for it in items_for_sig if isinstance(it, dict)),
    )
    cache = row.get('_runtime_display_items_cache') if isinstance(row.get('_runtime_display_items_cache'), dict) else {}
    if cache.get('sig') == sig:
        return [it for it in list(cache.get('value') or []) if isinstance(it, dict)]
    prepared = []
    for idx, src in enumerate(list(row.get('items') or [])):
        item = _rem_rebuild_item_amounts(_rem_strip_runtime_item_fields(src))
        item['_saved'] = True
        item['_pending_qty'] = 0.0
        item['_saved_qty_original'] = abs(safe_float(item.get('cantidad', 0.0)))
        item['_source_index'] = idx
        prepared.append(item)
    row['_runtime_display_items_cache'] = {'sig': sig, 'value': [copy.deepcopy(it) for it in prepared]}
    return prepared


def _rem_selected_item_index(self) -> int:
    tree = getattr(self, 'rem_items_tree', None)
    if tree is None:
        return -1
    try:
        sel = list(tree.selection() or [])
    except Exception:
        sel = []
    if not sel:
        return -1
    iid = str(sel[0] or '')
    if iid.startswith('item_'):
        try:
            return int(iid.split('_', 1)[1])
        except Exception:
            return -1
    return -1


def _rem_update_mod_button_text(self):
    btn_mod = getattr(self, 'rem_btn_mod_item', None)
    if btn_mod is not None:
        try:
            btn_mod.configure(text='Modificar línea')
        except Exception:
            pass
    btn_save = getattr(self, 'rem_btn_save_item', None)
    if btn_save is not None:
        try:
            btn_save.configure(text='Guardar cambios línea')
        except Exception:
            pass


def _rem_sync_edit_buttons(self):
    try:
        ctx = getattr(self, '_rem_item_edit_ctx', {}) or {}
    except Exception:
        ctx = {}
    raw_idx_ctx = ctx.get('index', -1)
    try:
        idx_ctx = int(raw_idx_ctx if raw_idx_ctx is not None else -1)
    except Exception:
        idx_ctx = -1
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    editing = 0 <= idx_ctx < len(items)
    has_selection = _rem_selected_item_index(self) >= 0
    btn_mod = getattr(self, 'rem_btn_mod_item', None)
    if btn_mod is not None:
        try:
            btn_mod.configure(state='normal' if has_selection else 'disabled')
        except Exception:
            pass
    btn_save = getattr(self, 'rem_btn_save_item', None)
    if btn_save is not None:
        try:
            btn_save.configure(state='normal' if editing else 'disabled')
        except Exception:
            pass
    btn_cancel = getattr(self, 'rem_btn_cancel_mod_item', None)
    if btn_cancel is not None:
        try:
            btn_cancel.configure(state='normal' if editing else 'disabled')
        except Exception:
            pass
    _rem_update_mod_button_text(self)



def _rem_clear_item_edit(self):
    try:
        self._rem_item_edit_ctx = {}
    except Exception:
        pass
    try:
        self.rem_item_edit_info_var.set('')
    except Exception:
        pass
    for attr_name, state in [('rem_codigo_entry', 'normal'), ('rem_cant_entry', 'normal'), ('rem_desc_entry', 'normal'), ('rem_unidad_combo', 'normal'), ('rem_precio_entry', 'normal')]:
        widget = getattr(self, attr_name, None)
        if widget is None:
            continue
        try:
            widget.configure(state=state)
        except Exception:
            pass
    _rem_sync_edit_buttons(self)



def _rem_accion_modificar_item(self):
    idx_sel = _rem_selected_item_index(self)
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    if 0 <= idx_sel < len(items):
        _rem_cargar_item_para_modificar(self)
        return
    messagebox.showwarning('Remitos', 'Seleccioná una línea para modificar.')


def _rem_item_popup(self, event=None):
    tree = getattr(self, 'rem_items_tree', None)
    if tree is None or event is None:
        return
    try:
        iid = tree.identify_row(event.y)
        if iid:
            tree.selection_set(iid)
            tree.focus(iid)
    except Exception:
        pass
    idx = _rem_selected_item_index(self)
    row = None
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    if 0 <= idx < len(items):
        row = items[idx]
    menu = tk.Menu(tree, tearoff=0)
    state = 'normal' if isinstance(row, dict) else 'disabled'
    menu.add_command(label='Cargar línea para modificar', command=lambda: _rem_cargar_item_para_modificar(self), state=state)
    menu.add_command(label='Quitar línea seleccionada', command=lambda: _rem_quitar_item(self), state=state)
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()
        except Exception:
            pass


def _rem_cargar_item_para_modificar(self, _event=None):
    idx = _rem_selected_item_index(self)
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    if idx < 0 or idx >= len(items):
        messagebox.showwarning('Remitos', 'Seleccioná una línea para modificar.')
        return
    row = items[idx]
    try:
        self.rem_codigo_var.set(str(row.get('codigo', '') or ''))
        self.rem_desc_var.set(str(row.get('descripcion', '') or ''))
        self.rem_unidad_var.set(str(row.get('unidad', '') or 'UNIDAD'))
        self.rem_cant_var.set(str(round(safe_float(row.get('cantidad', 0.0)), 2)))
        self.rem_precio_var.set(str(round(safe_float(row.get('precio_unit', 0.0)), 2)) if abs(safe_float(row.get('precio_unit', 0.0))) > 0.0000001 else '')
        self.rem_iva_var.set(_rem_fmt_iva_pct(row.get('iva_pct', 0.0)))
    except Exception:
        pass
    self._rem_item_edit_ctx = {
        'index': idx,
        'saved': bool(row.get('_saved', False)),
        'producto_id': int(row.get('producto_id') or 0),
        'codigo': str(row.get('codigo', '') or ''),
        'cantidad': abs(safe_float(row.get('cantidad', 0.0))),
        'unidad': str(row.get('unidad', '') or 'UNIDAD'),
    }
    saved = bool(row.get('_saved', False))
    if saved:
        info = 'Editando una línea ya guardada de un remito abierto. Podés cambiar cantidad, descripción, unidad, precio e IVA. Al guardar el remito se recalcula stock, PDF y cuenta corriente si corresponde.'
        for attr_name, state in [('rem_codigo_entry', 'readonly'), ('rem_cant_entry', 'normal'), ('rem_unidad_combo', 'normal')]:
            widget = getattr(self, attr_name, None)
            if widget is not None:
                try:
                    widget.configure(state=state)
                except Exception:
                    pass
    else:
        info = 'Editando una línea pendiente. Podés ajustar producto, unidad, cantidad, precio e IVA. Cuando termines, apretá "Guardar cambios línea".'
    try:
        self.rem_item_edit_info_var.set(info)
    except Exception:
        pass
    _rem_sync_edit_buttons(self)


def _rem_modificar_item(self):
    ctx = getattr(self, '_rem_item_edit_ctx', {}) or {}
    raw_idx = ctx.get('index', -1)
    try:
        idx = int(raw_idx if raw_idx is not None else -1)
    except Exception:
        idx = -1
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    if idx < 0 or idx >= len(items):
        idx_sel = _rem_selected_item_index(self)
        if 0 <= idx_sel < len(items):
            _rem_cargar_item_para_modificar(self)
            return
        messagebox.showwarning('Remitos', 'Seleccioná una línea para modificar.')
        _rem_clear_item_edit(self)
        return
    row = items[idx]
    saved = bool(ctx.get('saved', False))
    if saved:
        codigo_nuevo = str(self.rem_codigo_var.get() or '').strip()
        cantidad_nueva = abs(safe_float(self.rem_cant_var.get()))
        if codigo_nuevo and codigo_nuevo != str(ctx.get('codigo', '') or ''):
            messagebox.showwarning('Remitos', 'En líneas ya guardadas no se puede cambiar el código/producto desde acá. Si necesitás otro producto, quitá esta línea y agregá el producto correcto.')
            return
        if cantidad_nueva <= 0:
            messagebox.showwarning('Remitos', 'Ingresá una cantidad mayor a 0.')
            return
        precio_txt = str(self.rem_precio_var.get() or '').strip()
        precio_unit = safe_float(precio_txt) if precio_txt else 0.0
        iva_pct = _rem_safe_iva_pct(self.rem_iva_var.get(), row.get('iva_pct', 0.0))
        unidad = str(self.rem_unidad_var.get() or row.get('unidad', '') or 'UNIDAD').strip() or 'UNIDAD'
        row['descripcion'] = str(self.rem_desc_var.get() or row.get('descripcion', '') or '').strip()
        row['unidad'] = unidad
        row['cantidad'] = cantidad_nueva
        row['precio_unit'] = precio_unit
        row['iva_pct'] = iva_pct
        try:
            if bool(row.get('producto_no_registrado', False)) or int(row.get('producto_id') or 0) <= 0:
                row['stock_previo'] = 0.0
                row['stock_resultante'] = 0.0
            else:
                row['stock_resultante'] = safe_float(row.get('stock_previo', 0.0)) - cantidad_nueva
        except Exception:
            pass
        if abs(precio_unit) > 0.0000001:
            try:
                self.rem_usa_precios_var.set(True)
            except Exception:
                pass
        items[idx] = _rem_rebuild_item_amounts(row)
    else:
        codigo = str(self.rem_codigo_var.get() or '').strip()
        descripcion = str(self.rem_desc_var.get() or '').strip()
        cantidad = abs(safe_float(self.rem_cant_var.get()))
        if cantidad <= 0:
            messagebox.showwarning('Remitos', 'Ingresá una cantidad mayor a 0.')
            return
        prod = _rem_find_producto(self, codigo=codigo, descripcion=descripcion)
        if prod:
            codigo_final = str(prod.get('codigo_interno', '') or prod.get('codigo', '') or codigo).strip()
            desc_final = str(prod.get('descripcion', '') or descripcion or codigo_final).strip()
            unidad = str(self.rem_unidad_var.get() or _rem_producto_unidad(prod) or 'UNIDAD').strip() or 'UNIDAD'
            producto_id = int(prod.get('id') or 0)
            stock_previo = safe_float(stock_get_actual(self, producto_id))
            stock_resultante = stock_previo - cantidad
            no_registrado = False
        else:
            codigo_final = str(codigo or '').strip()
            desc_final = str(descripcion or codigo_final or '').strip()
            if not desc_final:
                messagebox.showwarning('Remitos', 'Ingresá una descripción para el ítem manual.')
                return
            unidad = str(self.rem_unidad_var.get() or 'UNIDAD').strip() or 'UNIDAD'
            producto_id = 0
            stock_previo = 0.0
            stock_resultante = 0.0
            no_registrado = True
        precio_txt = str(self.rem_precio_var.get() or '').strip()
        precio_unit = safe_float(precio_txt) if (bool(self.rem_usa_precios_var.get()) or precio_txt) else 0.0
        iva_pct = _rem_safe_iva_pct(self.rem_iva_var.get(), 0.0)
        new_row = {
            'producto_id': producto_id,
            'producto_no_registrado': no_registrado,
            'fecha_entrega': str(self.rem_fecha_var.get() or '').strip() or hoy_str(),
            'codigo': codigo_final,
            'descripcion': desc_final,
            'unidad': unidad,
            'cantidad': cantidad,
            'precio_unit': precio_unit,
            'iva_pct': iva_pct,
            'stock_previo': stock_previo,
            'stock_resultante': stock_resultante,
        }
        if abs(precio_unit) > 0.0000001:
            try:
                self.rem_usa_precios_var.set(True)
            except Exception:
                pass
        items[idx] = _rem_rebuild_item_amounts(new_row)
    self.rem_items_actuales = items
    _rem_refrescar_items_tree(self)
    _rem_refrescar_combo_abiertos(self)
    _rem_clear_item_edit(self)
    self.rem_codigo_var.set('')
    self.rem_desc_var.set('')
    self.rem_unidad_var.set('UNIDAD')
    self.rem_cant_var.set('1')
    if not bool(self.rem_usa_precios_var.get()):
        self.rem_precio_var.set('')


def _rem_default_payload() -> dict:
    return copy.deepcopy(REMITOS_DEFAULT)


def _rem_ensure_root(self) -> dict:
    root = getattr(self, 'remitos', None)
    if not isinstance(root, dict):
        root = _rem_default_payload()
        self.remitos = root
    meta = root.setdefault('_meta', {})
    try:
        meta['next_id'] = int(meta.get('next_id', 1) or 1)
    except Exception:
        meta['next_id'] = 1
    try:
        meta['next_num'] = int(meta.get('next_num', 1) or 1)
    except Exception:
        meta['next_num'] = 1
    if not isinstance(root.get('items'), list):
        root['items'] = []
    return root


def _rem_cliente_key(self, row: dict | None, ensure: bool = False) -> str:
    if not isinstance(row, dict):
        return ''
    if str(row.get('_rem_special', '') or '').strip() == 'consumidor_final':
        return REM_CONSUMIDOR_FINAL_KEY
    try:
        fn = getattr(self, '_cli_key_for_record', None)
        if callable(fn):
            value = str(fn(row, ensure=ensure) or '').strip()
            if value:
                return value
    except Exception:
        pass
    return solo_digitos(row.get('cuit', '')) or str(row.get('_uid', '') or row.get('UID_INTERNO', '') or '').strip()



def _rem_cliente_find_by_key(self, key: str):
    key_txt = str(key or '').strip()
    if not key_txt:
        return None
    if key_txt == REM_CONSUMIDOR_FINAL_KEY:
        return _rem_consumidor_final_row()
    try:
        fn = getattr(self, '_cli_find_by_key', None)
        if callable(fn):
            row = fn(key_txt)
            if row is not None:
                return row
    except Exception:
        pass
    return (_rem_clients_cache_get(self).get('by_key') or {}).get(key_txt)



def _rem_cliente_display(self, row: dict | None) -> str:
    if not isinstance(row, dict):
        return ''
    if str(row.get('_rem_special', '') or '').strip() == 'consumidor_final':
        return 'CONSUMIDOR FINAL'
    nombre = str(row.get('nombre', '') or '').strip()
    cuit = str(row.get('cuit', '') or '').strip()
    if cuit:
        return f'{nombre} | CUIT: {cuit}'
    return f'{nombre} | SIN CUIT'



def _rem_get_selected_key(self, combo_value: str | None = None) -> str:
    value = str(combo_value if combo_value is not None else getattr(self, 'rem_cliente_var', tk.StringVar()).get() or '').strip()
    mapping = getattr(self, '_rem_combo_map', {}) or {}
    key = str(mapping.get(value) or '').strip()
    if key:
        return key
    return str((_rem_clients_cache_get(self).get('label_to_key') or {}).get(value) or '').strip()



def _rem_record_token(row: dict | None) -> str:
    if not isinstance(row, dict):
        return ''
    key = str(row.get('cliente_key', '') or '').strip()
    if key:
        return key
    nombre = str(row.get('cliente_nombre', '') or '').strip()
    return f"manual::{nombre.casefold()}" if nombre else ''


def _rem_current_context_token(self) -> str:
    try:
        manual = bool(getattr(self, 'rem_cliente_manual_var', tk.BooleanVar(value=False)).get())
    except Exception:
        manual = False
    if manual:
        try:
            nombre = str(getattr(self, 'rem_manual_nombre_var', tk.StringVar()).get() or '').strip()
        except Exception:
            nombre = ''
        return f"manual::{nombre.casefold()}" if nombre else ''
    return _rem_get_selected_key(self)


def _rem_is_open_record(row: dict | None) -> bool:
    return str((row or {}).get('estado', '') or '').strip().upper() == 'ABIERTO'


def _rem_is_facturado_record(row: dict | None) -> bool:
    row = row if isinstance(row, dict) else {}
    if bool(row.get('facturado', False)):
        return True
    refs = list(row.get('facturas_vinculadas') or [])
    return bool(refs)


def _rem_factura_link_summary(row: dict | None) -> str:
    row = row if isinstance(row, dict) else {}
    refs = list(row.get('facturas_vinculadas') or [])
    ref = refs[-1] if refs else {}
    tipo = str(ref.get('tipo', '') or row.get('factura_vinculada_tipo', '') or '').strip()
    pv = str(ref.get('pto_vta', '') or row.get('factura_vinculada_pto_vta', '') or '').strip()
    nro = str(ref.get('nro', '') or row.get('factura_vinculada_nro', '') or '').strip()
    fecha = str(ref.get('fecha', '') or row.get('facturado_fecha', '') or '').strip()
    estado = str(ref.get('estado', '') or row.get('facturacion_estado', '') or '').strip()
    partes = []
    if tipo:
        partes.append(tipo)
    comp = '-'.join([x for x in (pv, nro) if x])
    if comp:
        partes.append(comp)
    if fecha:
        partes.append(fecha)
    if estado:
        partes.append(estado)
    return ' | '.join(partes)


def _rem_estado_hist_display(row: dict | None) -> str:
    row = row if isinstance(row, dict) else {}
    estado = str(row.get('estado', '') or '').strip().upper()
    if estado == 'ANULADO':
        return 'ANULADO'
    if _rem_is_facturado_record(row):
        if estado == 'ABIERTO':
            return 'ABIERTO / FACT.'
        return 'FACTURADO'
    return estado



def _rem_find_record_by_id(self, rem_id: int, refresh: bool = False):
    try:
        rem_id = int(rem_id or 0)
    except Exception:
        rem_id = 0
    if rem_id <= 0:
        return None
    if refresh:
        _rem_reload_root_from_repo(self)
    return (_rem_remitos_index_get(self).get('by_id') or {}).get(rem_id)



def _rem_open_display(row: dict | None) -> str:
    if not isinstance(row, dict):
        return ''
    numero = str(row.get('numero', '') or '').strip() or f"ID {int(row.get('id') or 0)}"
    cliente = str(row.get('cliente_nombre', '') or '').strip() or 'Cliente casual'
    fecha_desde = str(row.get('fecha_apertura', '') or row.get('fecha', '') or '').strip()
    fecha_hasta = str(row.get('fecha_ultima_entrega', '') or row.get('fecha', '') or '').strip()
    rango = fecha_desde
    if fecha_desde and fecha_hasta and fecha_hasta != fecha_desde:
        rango = f"{fecha_desde} → {fecha_hasta}"
    elif fecha_hasta:
        rango = fecha_hasta
    return f"{numero} | {cliente} | {rango} | $ {fmt_money_es(safe_float(row.get('total', 0.0)))}"



def _rem_refrescar_combo_abiertos(self):
    combo = getattr(self, 'rem_abierto_combo', None)
    token = _rem_current_context_token(self)
    index = _rem_remitos_index_get(self)
    combo_cache = dict(((index.get('open_combo_cache') or {}).get(token) or {})) if token else {}
    mapping = dict(combo_cache.get('mapping') or {})
    values = list(combo_cache.get('values') or [])
    sig = (token, tuple(values), tuple((mapping.get(v) or 0) for v in values), tuple(combo_cache.get('version') or ()))
    if getattr(self, '_rem_open_combo_sig', None) != sig:
        try:
            self._rem_open_combo_sig = sig
        except Exception:
            pass
        self._rem_open_map = mapping
        if combo is not None:
            try:
                combo['values'] = values
            except Exception:
                pass
    else:
        self._rem_open_map = mapping
    current = str(getattr(self, 'rem_abierto_sel_var', tk.StringVar()).get() or '').strip()
    if current and current not in mapping:
        try:
            self.rem_abierto_sel_var.set('')
        except Exception:
            pass
        current = ''
    if current and current in mapping:
        row = _rem_find_record_by_id(self, mapping.get(current))
        if row is not None:
            try:
                self.rem_abierto_info_var.set(f"Trabajando sobre remito abierto: {str(row.get('numero', '') or '')}")
            except Exception:
                pass
            _rem_refresh_lock_status(self, row)
            return
    try:
        if values:
            self.rem_abierto_info_var.set('Podés seguir cargando sobre un remito abierto existente o crear uno nuevo.')
            self.rem_lock_info_var.set('Estado de edición: seleccioná un remito abierto para ver si está tomado.')
        else:
            self.rem_abierto_info_var.set('No hay remitos abiertos para el cliente actual.')
            self.rem_lock_info_var.set('Estado de edición: no hay remitos abiertos para el cliente actual.')
    except Exception:
        pass



def _rem_aplicar_record_a_formulario(self, row: dict | None, dejar_abierto: bool = True):
    if not isinstance(row, dict):
        return
    ctx_prev = _rem_form_ctx_get(self)
    if int(ctx_prev.get('remito_id') or 0) != int(row.get('id') or 0):
        _rem_release_form_lock(self)
    lock_meta = None
    if _rem_is_open_record(row):
        ok, lock_meta = _rem_acquire_row_lock(self, row, detail='EDICION_REMITO_ABIERTO')
        if not ok:
            return
    else:
        _rem_release_form_lock(self)
    origen = str(row.get('cliente_origen', '') or '').strip()
    if origen == 'manual':
        try:
            self.rem_cliente_manual_var.set(True)
            self.rem_manual_nombre_var.set(str(row.get('cliente_nombre', '') or ''))
            self.rem_manual_cuit_var.set(str(row.get('cliente_cuit', '') or ''))
            self.rem_manual_tel_var.set(str(row.get('cliente_telefono', '') or ''))
            self.rem_manual_dir_var.set(str(row.get('cliente_direccion', '') or ''))
            self.rem_cliente_var.set('')
        except Exception:
            pass
    else:
        cli = _rem_cliente_find_by_key(self, str(row.get('cliente_key', '') or '').strip())
        try:
            self.rem_cliente_manual_var.set(False)
            self.rem_manual_nombre_var.set(str((cli or {}).get('nombre', '') or row.get('cliente_nombre', '') or ''))
            self.rem_manual_cuit_var.set(str((cli or {}).get('cuit', '') or row.get('cliente_cuit', '') or ''))
            self.rem_manual_tel_var.set(str((cli or {}).get('telefono', '') or row.get('cliente_telefono', '') or ''))
            self.rem_manual_dir_var.set(str((cli or {}).get('direccion', '') or row.get('cliente_direccion', '') or ''))
            if isinstance(cli, dict):
                self.rem_cliente_var.set(_rem_cliente_display(self, cli))
        except Exception:
            pass
    try:
        self.rem_numero_var.set(str(row.get('numero', '') or ''))
        self.rem_modo_var.set('A cuenta corriente' if str(row.get('modo', '') or '').upper() == 'CTACTE' else 'Solo entrega')
        self.rem_iva_var.set(_rem_fmt_iva_pct(row.get('iva_pct_default', 0.0)))
        self.rem_usa_precios_var.set(bool(row.get('usar_precios', False)))
        self.rem_mostrar_precios_pdf_var.set(bool(row.get('mostrar_precios_pdf', False)))
        self.rem_permitir_negativo_var.set(bool(row.get('permitir_stock_negativo', False)))
        self.rem_pdf_historial_var.set(bool(row.get('pdf_incluir_historial_entregas', True)))
        self.rem_obs_var.set(str(row.get('observaciones', '') or ''))
        self.rem_dejar_abierto_var.set(bool(dejar_abierto))
    except Exception:
        pass
    _rem_update_manual_state(self)
    _rem_refrescar_combo_abiertos(self)
    for label, rid in list((getattr(self, '_rem_open_map', {}) or {}).items()):
        if int(rid or 0) == int(row.get('id') or 0):
            try:
                self.rem_abierto_sel_var.set(label)
            except Exception:
                pass
            break
    try:
        self.rem_abierto_info_var.set(f"Trabajando sobre remito abierto: {str(row.get('numero', '') or '')}")
    except Exception:
        pass
    _rem_refresh_lock_status(self, row)
    try:
        self.rem_items_actuales = _rem_prepare_display_items_from_record(row)
    except Exception:
        self.rem_items_actuales = []
    _rem_set_form_ctx(self, row, lock_meta=lock_meta)
    _rem_refrescar_items_tree(self)
    _rem_clear_item_edit(self)
    _rem_register_audit(self, 'REMITO_ABIERTO_CARGADO', row=row, detalle=f"Se cargó el remito abierto {str(row.get('numero', '') or '')} para edición.")


def _rem_on_select_remito_abierto(self, _event=None):
    label = str(getattr(self, 'rem_abierto_sel_var', tk.StringVar()).get() or '').strip()
    rid = int((getattr(self, '_rem_open_map', {}) or {}).get(label) or 0)
    row = _rem_find_record_by_id(self, rid, refresh=True)
    if not isinstance(row, dict):
        try:
            self.rem_abierto_info_var.set('')
            self.rem_lock_info_var.set('Estado de edición: sin remito abierto seleccionado.')
        except Exception:
            pass
        return
    _rem_aplicar_record_a_formulario(self, row, dejar_abierto=True)



def _rem_find_producto(self, codigo: str = '', descripcion: str = '') -> dict | None:
    try:
        return _producto_buscar_para_stock(self, codigo=str(codigo or ''), descripcion=str(descripcion or ''))
    except Exception:
        pass
    codigo_norm = str(codigo or '').strip().casefold()
    desc_norm = str(descripcion or '').strip().casefold()
    index = _rem_products_index_get(self)
    if codigo_norm:
        row = (index.get('by_code') or {}).get(codigo_norm)
        if row is not None:
            return row
    if desc_norm:
        row = (index.get('by_desc') or {}).get(desc_norm)
        if row is not None:
            return row
    return None



def _rem_lookup_precio(self, producto: dict | None, codigo: str = '', descripcion: str = '') -> float:
    info = producto_precio_lista_info(self, producto, codigo=codigo, descripcion=descripcion)
    return safe_float((info or {}).get('precio_sugerido', 0.0) or 0.0)


def _rem_safe_iva_pct(value: object, default: float = 0.0) -> float:
    try:
        txt = str(value if value is not None else default).strip().replace('%', '').replace(',', '.')
        if not txt:
            return float(default)
        return float(txt)
    except Exception:
        return float(default)


def _rem_fmt_iva_pct(value: object) -> str:
    pct = _rem_safe_iva_pct(value, 0.0)
    return str(int(round(pct))) if abs(pct - round(pct)) < 1e-9 else ('%.2f' % pct).rstrip('0').rstrip('.')


def _rem_calc_amounts(items: list[dict]) -> tuple[float, float, float, float]:
    qty_total = 0.0
    subtotal_neto = 0.0
    iva_total = 0.0
    total_general = 0.0
    for row in list(items or []):
        qty_total += safe_float(row.get('cantidad', 0.0))
        neto = safe_float(row.get('subtotal_neto', None))
        if abs(neto) <= 0.0000001:
            neto = round(safe_float(row.get('cantidad', 0.0)) * safe_float(row.get('precio_unit', 0.0)), 2)
        iva_importe = safe_float(row.get('iva_importe', None))
        if abs(iva_importe) <= 0.0000001 and abs(neto) > 0.0000001:
            iva_importe = round(neto * _rem_safe_iva_pct(row.get('iva_pct', 0.0), 0.0) / 100.0, 2)
        total = safe_float(row.get('total', None))
        if abs(total) <= 0.0000001 and (abs(neto) > 0.0000001 or abs(iva_importe) > 0.0000001):
            total = round(neto + iva_importe, 2)
        subtotal_neto += neto
        iva_total += iva_importe
        total_general += total
    return qty_total, round(subtotal_neto, 2), round(iva_total, 2), round(total_general, 2)


def _rem_item_merge_key(row: dict | None) -> tuple:
    row = row if isinstance(row, dict) else {}
    try:
        producto_id = int(row.get('producto_id') or 0)
    except Exception:
        producto_id = 0
    codigo = str(row.get('codigo', '') or '').strip().casefold()
    descripcion = str(row.get('descripcion', '') or '').strip().casefold()
    unidad = str(row.get('unidad', '') or 'UNIDAD').strip().casefold()
    precio_unit = round(safe_float(row.get('precio_unit', 0.0)), 6)
    iva_pct = round(_rem_safe_iva_pct(row.get('iva_pct', 0.0), 0.0), 6)
    return (producto_id, codigo, descripcion, unidad, precio_unit, iva_pct)


def _rem_rebuild_item_amounts(row: dict) -> dict:
    qty = abs(safe_float(row.get('cantidad', 0.0)))
    precio_unit = safe_float(row.get('precio_unit', 0.0))
    iva_pct = _rem_safe_iva_pct(row.get('iva_pct', 0.0), 0.0)
    subtotal_neto = round(qty * precio_unit, 2)
    iva_importe = round(subtotal_neto * iva_pct / 100.0, 2)
    total = round(subtotal_neto + iva_importe, 2)
    row['unidad'] = str(row.get('unidad', '') or 'UNIDAD').strip() or 'UNIDAD'
    row['cantidad'] = qty
    row['precio_unit'] = precio_unit
    row['iva_pct'] = iva_pct
    row['subtotal_neto'] = subtotal_neto
    row['iva_importe'] = iva_importe
    row['total'] = total
    return row


def _rem_current_user_name(self) -> str:
    try:
        current = getattr(self, 'usuario_actual', None)
        if isinstance(current, dict):
            for key in ('usuario', 'nombre', 'email'):
                value = str(current.get(key, '') or '').strip()
                if value:
                    return value
        value = str(current or '').strip()
        if value:
            return value
    except Exception:
        pass
    return 'sistema'


def _rem_build_event_items(stock_jobs: list[tuple[dict, float]], fecha: str) -> list[dict]:
    event_items: list[dict] = []
    for src, qty in list(stock_jobs or []):
        qty_val = abs(safe_float(qty))
        if qty_val <= 0.0000001:
            continue
        row = _rem_strip_runtime_item_fields(src)
        row['cantidad'] = qty_val
        row['fecha_entrega'] = str(fecha or row.get('fecha_entrega', '') or hoy_str())
        event_items.append(_rem_rebuild_item_amounts(row))
    return _rem_merge_item_rows([], event_items)


def _rem_build_entrega_event(self, *, record: dict | None, numero: str, fecha: str, now_iso: str, stock_jobs: list[tuple[dict, float]], origen: str) -> dict | None:
    event_items = _rem_build_event_items(stock_jobs, fecha)
    if not event_items:
        return None
    qty_total, subtotal_neto, iva_total, total_general = _rem_calc_amounts(event_items)
    hist = list((record or {}).get('entregas_historial') or [])
    next_id = 1
    for item in hist:
        try:
            next_id = max(next_id, int(item.get('id') or 0) + 1)
        except Exception:
            continue
    stamp = None
    try:
        stamp = datetime.fromisoformat(str(now_iso or '').strip())
    except Exception:
        stamp = datetime.now()
    return {
        'id': next_id,
        'numero': str(numero or ''),
        'origen': str(origen or 'AGREGADO').strip().upper() or 'AGREGADO',
        'fecha': str(fecha or hoy_str()),
        'hora': stamp.strftime('%H:%M:%S'),
        'timestamp': stamp.isoformat(timespec='seconds'),
        'usuario': _rem_current_user_name(self),
        'items_count': len(event_items),
        'cantidad_total': qty_total,
        'subtotal_neto': subtotal_neto,
        'iva_total': iva_total,
        'total': total_general,
        'items': event_items,
    }


def _rem_append_entrega_event(record: dict | None, event: dict | None):
    if not isinstance(record, dict) or not isinstance(event, dict):
        return
    hist = list(record.get('entregas_historial') or [])
    hist.append(copy.deepcopy(event))
    hist.sort(key=lambda it: str(it.get('timestamp', '') or ''))
    record['entregas_historial'] = hist
    record['entregas_count'] = len(hist)


def _rem_get_entregas_historial(row: dict | None) -> list[dict]:
    row = row if isinstance(row, dict) else {}
    cache = row.get('_runtime_entregas_cache') if isinstance(row.get('_runtime_entregas_cache'), dict) else {}
    sig = (
        str(row.get('updated_at', '') or ''),
        int(row.get('entregas_count') or 0),
        len(list(row.get('items') or [])),
    )
    if cache.get('sig') == sig:
        return [it for it in list(cache.get('value') or []) if isinstance(it, dict)]
    hist = [copy.deepcopy(it) for it in list(row.get('entregas_historial') or []) if isinstance(it, dict)]
    if hist:
        hist.sort(key=lambda it: str(it.get('timestamp', '') or ''))
        row['_runtime_entregas_cache'] = {'sig': sig, 'value': [copy.deepcopy(it) for it in hist]}
        return hist
    items = list(row.get('items') or [])
    if not items:
        row['_runtime_entregas_cache'] = {'sig': sig, 'value': []}
        return []
    fecha = str(row.get('fecha_apertura', '') or row.get('fecha', '') or row.get('fecha_ultima_entrega', '') or '').strip() or hoy_str()
    timestamp = str(row.get('created_at', '') or row.get('updated_at', '') or '').strip()
    if not timestamp:
        parsed = parse_fecha_ddmmyyyy(fecha)
        timestamp = (parsed or datetime.now()).isoformat(timespec='seconds')
    usuario = str(row.get('usuario', '') or row.get('usuario_apertura', '') or 'sistema').strip() or 'sistema'
    event_items = _rem_merge_item_rows([], items)
    qty_total, subtotal_neto, iva_total, total_general = _rem_calc_amounts(event_items)
    try:
        stamp = datetime.fromisoformat(timestamp)
        hora = stamp.strftime('%H:%M:%S')
    except Exception:
        hora = ''
    built = [{
        'id': 1,
        'numero': str(row.get('numero', '') or ''),
        'origen': 'APERTURA',
        'fecha': fecha,
        'hora': hora,
        'timestamp': timestamp,
        'usuario': usuario,
        'items_count': len(event_items),
        'cantidad_total': qty_total,
        'subtotal_neto': subtotal_neto,
        'iva_total': iva_total,
        'total': total_general,
        'items': event_items,
    }]
    row['_runtime_entregas_cache'] = {'sig': sig, 'value': [copy.deepcopy(it) for it in built]}
    return built


def _rem_entrega_detalle_resumen(entrega: dict | None, max_items: int = 4) -> str:
    entrega = entrega if isinstance(entrega, dict) else {}
    parts = []
    for item in list(entrega.get('items') or []):
        codigo = str(item.get('codigo', '') or '').strip()
        desc = str(item.get('descripcion', '') or '').strip()
        nombre = codigo or desc or 'ITEM'
        if codigo and desc:
            nombre = f'{codigo} {desc}'
        parts.append(f"{nombre} x {fmt_money_es(safe_float(item.get('cantidad', 0.0)))}")
    if not parts:
        return '-'
    if len(parts) > max_items:
        return '; '.join(parts[:max_items]) + f' ... (+{len(parts) - max_items})'
    return '; '.join(parts)



def _rem_refresh_entregas_tree(self, force: bool = False):
    tree = getattr(self, 'rem_entregas_tree', None)
    if tree is None:
        return
    if not force and not _rem_history_tab_active(self):
        _rem_mark_dirty(self, 'entregas')
        return
    row = _rem_selected_history_record(self)
    entregas_hist = _rem_get_entregas_historial(row)
    entregas = list(reversed(entregas_hist))
    numero = str((row or {}).get('numero', '') or '').strip()
    cliente = str((row or {}).get('cliente_nombre', '') or '').strip()
    try:
        if numero:
            self.rem_entregas_info_var.set(f'Detalle de entregas: {numero} | {cliente or "Cliente"}')
        else:
            self.rem_entregas_info_var.set('Seleccioná un remito para ver sus entregas.')
    except Exception:
        pass
    first_ts = str((entregas[0] or {}).get('timestamp', '') or '') if entregas else ''
    last_ts = str((entregas[-1] or {}).get('timestamp', '') or '') if entregas else ''
    sig = (int((row or {}).get('id') or 0), str((row or {}).get('updated_at', '') or ''), int((row or {}).get('entregas_count') or len(entregas)), first_ts, last_ts)
    if getattr(self, '_rem_entregas_tree_sig', None) == sig:
        return
    try:
        self._rem_entregas_tree_sig = sig
    except Exception:
        pass
    rows = []
    for entrega in entregas:
        eid = int(entrega.get('id') or 0)
        rows.append((f'entrega_{eid}', (
            str(entrega.get('fecha', '') or ''),
            str(entrega.get('hora', '') or ''),
            str(entrega.get('usuario', '') or ''),
            str(entrega.get('origen', '') or ''),
            str(entrega.get('items_count', '') or ''),
            fmt_money_es(safe_float(entrega.get('cantidad_total', 0.0))),
            fmt_money_es(safe_float(entrega.get('total', 0.0))),
            _rem_entrega_detalle_resumen(entrega),
        )))
    _rem_tree_apply_rows_async(self, tree, rows, job_name='rem_entregas_render')



def _rem_merge_item_rows(base_items: list[dict] | None, incoming_items: list[dict] | None) -> list[dict]:
    merged: list[dict] = []
    index_by_key: dict[tuple, int] = {}

    def _push(src: dict | None):
        if not isinstance(src, dict):
            return
        row = _rem_rebuild_item_amounts(copy.deepcopy(src))
        key = _rem_item_merge_key(row)
        pos = index_by_key.get(key)
        if pos is None:
            fechas = []
            fecha_txt = str(row.get('fecha_entrega', '') or '').strip()
            if fecha_txt:
                fechas.append(fecha_txt)
            row['fechas_entrega'] = fechas
            merged.append(row)
            index_by_key[key] = len(merged) - 1
            return
        dst = merged[pos]
        dst['cantidad'] = round(abs(safe_float(dst.get('cantidad', 0.0))) + abs(safe_float(row.get('cantidad', 0.0))), 6)
        fechas = list(dst.get('fechas_entrega') or [])
        fecha_txt = str(row.get('fecha_entrega', '') or '').strip()
        if fecha_txt and fecha_txt not in fechas:
            fechas.append(fecha_txt)
        dst['fechas_entrega'] = fechas
        if len(fechas) <= 1:
            dst['fecha_entrega'] = fechas[0] if fechas else fecha_txt
        else:
            dst['fecha_entrega'] = 'VARIAS'
        if abs(safe_float(dst.get('stock_previo', 0.0))) <= 0.0000001 and abs(safe_float(row.get('stock_previo', 0.0))) > 0.0000001:
            dst['stock_previo'] = safe_float(row.get('stock_previo', 0.0))
        dst['stock_resultante'] = safe_float(row.get('stock_resultante', dst.get('stock_resultante', 0.0)))
        _rem_rebuild_item_amounts(dst)

    for src in list(base_items or []):
        _push(src)
    for src in list(incoming_items or []):
        _push(src)
    return merged


def _rem_calc_totals(items: list[dict]) -> tuple[float, float]:
    qty_total, _subtotal_neto, _iva_total, total_general = _rem_calc_amounts(items)
    return qty_total, total_general


def _rem_tree_selected_index(tree: ttk.Treeview) -> int:
    try:
        sel = tree.selection()
        if not sel:
            return -1
        iid = str(sel[0])
        if iid.startswith('item_'):
            return int(iid.split('_', 1)[1])
    except Exception:
        pass
    return -1


def _rem_unique_pdf_path(folder: str, numero: str, cliente: str) -> str:
    os.makedirs(folder, exist_ok=True)
    fecha_stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    stem = f'REMITO_{sanitize_name(numero or "SINNUM", 40)}_{sanitize_name(cliente or "CLIENTE", 40)}_{fecha_stamp}'
    base = os.path.join(folder, stem + '.pdf')
    if not os.path.exists(base):
        return base
    idx = 2
    while True:
        candidate = os.path.join(folder, f'{stem}_{idx}.pdf')
        if not os.path.exists(candidate):
            return candidate
        idx += 1


def _rem_build_pdf_folder(self, remito: dict) -> str:
    cliente = str(remito.get('cliente_nombre', '') or '').strip() or 'CLIENTE_CASUAL'
    fecha = str(remito.get('fecha', '') or hoy_str())
    try:
        shared_folder = build_shared_document_folder(
            self,
            kind='pdf',
            tipo='REMITOS',
            entidad=cliente,
            fecha=fecha,
            usar_entidad=True,
            usar_fecha=True,
            subfolders=None,
            create=True,
        )
        if shared_folder:
            return shared_folder
    except Exception:
        pass
    dt = parse_fecha_ddmmyyyy(fecha) or datetime.now()
    month_folder = f'{dt.month:02d}-{dt.year:04d}'
    folder = os.path.join(cfg.CARPETA_REMITOS, sanitize_name(cliente) or 'CLIENTE_CASUAL', f'{dt.year:04d}', month_folder)
    os.makedirs(folder, exist_ok=True)
    return folder


def _rem_choose_pdf_path(self, row: dict | None, numero: str, cliente: str, fecha: str) -> str:
    existing = ''
    if isinstance(row, dict):
        existing = str(row.get('pdf_path', '') or '').strip()
    if existing:
        try:
            folder = os.path.dirname(existing) or ''
            if folder:
                os.makedirs(folder, exist_ok=True)
            return existing
        except Exception:
            return existing
    folder = _rem_build_pdf_folder(self, {'cliente_nombre': cliente, 'fecha': fecha})
    return _rem_unique_pdf_path(folder, numero, cliente)


def _rem_delete_pdf_file(path: str | None) -> bool:
    file_path = str(path or '').strip()
    file_path = resolver_ruta_archivo_generado(file_path, kind="pdf", search=True)
    if not file_path or not os.path.exists(file_path):
        return False
    os.remove(file_path)
    return True


def _rem_offer_open_pdf(path: str | None, title: str = 'Remitos', message: str = 'PDF generado correctamente.\n\n¿Querés abrirlo ahora?') -> bool:
    file_path = str(path or '').strip()
    file_path = resolver_ruta_archivo_generado(file_path, kind="pdf", search=True)
    if not file_path or not os.path.exists(file_path):
        return False
    try:
        if not messagebox.askyesno(title, message):
            return False
    except Exception:
        return False
    try:
        abrir_pdf(file_path)
        return True
    except Exception:
        return False


def _rem_update_manual_state(self):
    manual = bool(getattr(self, 'rem_cliente_manual_var', tk.BooleanVar(value=False)).get())
    state_combo = 'disabled' if manual else 'readonly'
    state_entry = 'normal' if manual else 'disabled'
    try:
        self.rem_combo.configure(state=state_combo)
    except Exception:
        pass
    frame = getattr(self, 'rem_manual_frame', None)
    item_box = getattr(self, 'rem_item_box', None)
    if manual:
        try:
            if frame is not None and not frame.winfo_manager():
                pack_kwargs = dict(getattr(self, '_rem_manual_pack_kwargs', {}) or {})
                if item_box is not None:
                    pack_kwargs.setdefault('before', item_box)
                frame.pack(**pack_kwargs)
        except Exception:
            pass
    else:
        try:
            if frame is not None and frame.winfo_manager():
                frame.pack_forget()
        except Exception:
            pass
    widgets = list(getattr(self, '_rem_manual_widgets', []) or [])
    for widget in widgets:
        try:
            widget.configure(state=state_entry)
            # V37: algunos temas/estados dejaban el Entry visualmente activo pero
            # sin aceptar escritura al alternar cliente casual/manual. Forzamos
            # permisos de edición y foco cuando se activa manual.
            if manual:
                try:
                    widget.configure(readonlybackground='white')
                except Exception:
                    pass
                try:
                    widget.configure(takefocus=True)
                except Exception:
                    pass
        except Exception:
            pass
    if manual:
        try:
            self.rem_cliente_var.set('')
        except Exception:
            pass
        try:
            if widgets:
                self.after(50, lambda w=widgets[0]: (w.focus_set(), w.icursor('end')))
        except Exception:
            pass
    _rem_refrescar_combo_abiertos(self)


def _rem_limpiar_formulario(self):
    try:
        _rem_release_form_lock(self)
    except Exception:
        pass
    try:
        self.rem_fecha_var.set(hoy_str())
        self.rem_numero_var.set('')
        self.rem_cliente_var.set('')
        self.rem_cliente_manual_var.set(False)
        self.rem_manual_nombre_var.set('')
        self.rem_manual_cuit_var.set('')
        self.rem_manual_tel_var.set('')
        self.rem_manual_dir_var.set('')
        self.rem_obs_var.set('')
        self.rem_codigo_var.set('')
        self.rem_desc_var.set('')
        self.rem_unidad_var.set('UNIDAD')
        self.rem_cant_var.set('1')
        self.rem_precio_var.set('')
        self.rem_iva_var.set('0')
        self.rem_modo_var.set('Solo entrega')
        self.rem_usa_precios_var.set(False)
        self.rem_mostrar_precios_pdf_var.set(False)
        self.rem_permitir_negativo_var.set(False)
        self.rem_pdf_historial_var.set(True)
        self.rem_dejar_abierto_var.set(True)
        self.rem_abierto_sel_var.set('')
        self.rem_abierto_info_var.set('')
        self.rem_lock_info_var.set('Estado de edición: sin remito abierto seleccionado.')
        self.rem_items_actuales = []
        _rem_update_manual_state(self)
        _rem_refrescar_items_tree(self)
        _rem_refrescar_combo_abiertos(self)
        _rem_clear_item_edit(self)
    except Exception:
        pass



def _rem_limpiar_formulario_por_etapas(self, al_terminar=None):
    """Limpia el formulario en callbacks cortos para no bloquear el bucle Tk."""
    try:
        _rem_release_form_lock(self)
    except Exception:
        pass
    t0 = time.perf_counter()
    try:
        self.rem_fecha_var.set(hoy_str())
        self.rem_numero_var.set('')
        self.rem_cliente_var.set('')
        self.rem_cliente_manual_var.set(False)
        self.rem_manual_nombre_var.set('')
        self.rem_manual_cuit_var.set('')
        self.rem_manual_tel_var.set('')
        self.rem_manual_dir_var.set('')
        self.rem_obs_var.set('')
        self.rem_codigo_var.set('')
        self.rem_desc_var.set('')
        self.rem_unidad_var.set('UNIDAD')
        self.rem_cant_var.set('1')
        self.rem_precio_var.set('')
        self.rem_iva_var.set('0')
        self.rem_modo_var.set('Solo entrega')
        self.rem_usa_precios_var.set(False)
        self.rem_mostrar_precios_pdf_var.set(False)
        self.rem_permitir_negativo_var.set(False)
        self.rem_pdf_historial_var.set(True)
        self.rem_dejar_abierto_var.set(True)
        self.rem_abierto_sel_var.set('')
        self.rem_abierto_info_var.set('')
        self.rem_lock_info_var.set('Estado de edición: sin remito abierto seleccionado.')
        self.rem_items_actuales = []
    except Exception:
        pass
    _rem_diag_timing('LIMPIAR_FORMULARIO_CAMPOS', time.perf_counter() - t0)

    etapas = [
        ('LIMPIAR_FORMULARIO_ESTADO_MANUAL', _rem_update_manual_state),
        ('LIMPIAR_FORMULARIO_ARBOL_ITEMS', _rem_refrescar_items_tree),
        ('LIMPIAR_FORMULARIO_COMBO_ABIERTOS', _rem_refrescar_combo_abiertos),
        ('LIMPIAR_FORMULARIO_EDICION_ITEM', _rem_clear_item_edit),
    ]
    def _siguiente(indice=0):
        if indice >= len(etapas):
            if callable(al_terminar):
                try:
                    al_terminar()
                except Exception as exc:
                    _rem_diag_timing('ERROR_CONTINUAR_TRAS_LIMPIEZA', 0.0, f'{type(exc).__name__}: {exc}')
            return
        nombre, funcion = etapas[indice]
        t_etapa = time.perf_counter()
        try:
            funcion(self)
        except Exception:
            pass
        _rem_diag_timing(nombre, time.perf_counter() - t_etapa)
        try:
            self.after(1, lambda: _siguiente(indice + 1))
        except Exception:
            _siguiente(indice + 1)
    try:
        self.after(1, _siguiente)
    except Exception:
        _siguiente()


# ===== UI =====


def _rem_refrescar_combo_clientes(self):
    cache = _rem_clients_cache_get(self)
    valores = list(cache.get('labels') or [])
    mapping = dict(cache.get('label_to_key') or {})
    sig = tuple(valores)
    self._rem_combo_map = mapping
    if getattr(self, '_rem_client_combo_sig', None) == sig:
        return
    try:
        self._rem_client_combo_sig = sig
    except Exception:
        pass
    try:
        self.rem_combo['values'] = valores
    except Exception:
        pass




def _rem_filtrar_combo_clientes(self):
    texto = str(getattr(self, 'rem_cli_buscar_var', tk.StringVar()).get() or '').strip()
    modo = str(getattr(self, 'rem_cli_buscar_por', tk.StringVar()).get() or 'Todos')
    cache = _rem_clients_cache_get(self)
    if not texto:
        valores = list(cache.get('labels') or [])
        mapping = dict(cache.get('label_to_key') or {})
    else:
        valores = []
        mapping = {}
        for row in list(cache.get('rows') or []):
            ok = True
            try:
                fn = getattr(self, '_cliente_match', None)
                if callable(fn):
                    ok = bool(fn(row, texto, modo))
            except Exception:
                ok = True
            if not ok:
                continue
            txt = _rem_cliente_display(self, row)
            key = _rem_cliente_key(self, row, ensure=False)
            if txt and key:
                valores.append(txt)
                mapping[txt] = key
        try:
            valores = sorted(valores, key=lambda x: x.casefold())
        except Exception:
            pass
    self._rem_combo_map = mapping
    sig = (texto.casefold(), modo.casefold(), tuple(valores))
    if getattr(self, '_rem_client_combo_sig', None) == sig:
        return
    try:
        self._rem_client_combo_sig = sig
    except Exception:
        pass
    try:
        self.rem_combo['values'] = valores
    except Exception:
        pass



def _rem_limpiar_busqueda(self):
    try:
        self.rem_cli_buscar_var.set('')
        self.rem_cli_buscar_por.set('Todos')
    except Exception:
        pass
    _rem_refrescar_combo_clientes(self)


def _rem_on_select_cliente(self, _event=None):
    try:
        if bool(self.rem_cliente_manual_var.get()):
            _rem_refrescar_combo_abiertos(self)
            return
    except Exception:
        _rem_refrescar_combo_abiertos(self)
        return
    key = _rem_get_selected_key(self)
    cli = _rem_cliente_find_by_key(self, key)
    if isinstance(cli, dict):
        try:
            self.rem_manual_nombre_var.set(str(cli.get('nombre', '') or ''))
            self.rem_manual_cuit_var.set(str(cli.get('cuit', '') or ''))
            self.rem_manual_tel_var.set(str(cli.get('telefono', '') or ''))
            self.rem_manual_dir_var.set(str(cli.get('direccion', '') or ''))
        except Exception:
            pass
    _rem_refrescar_combo_abiertos(self)


def _rem_schedule_autocompletar_producto(self, *_args):
    try:
        job = getattr(self, '_rem_autocomplete_job', None)
        if job:
            self.after_cancel(job)
    except Exception:
        pass
    try:
        self._rem_autocomplete_job = self.after(120, lambda: _rem_autocompletar_producto(self, source='codigo'))
    except Exception:
        try:
            _rem_autocompletar_producto(self, source='codigo')
        except Exception:
            pass


def _rem_autocompletar_producto(self, _event=None, source: str = ''):
    codigo = str(self.rem_codigo_var.get() or '').strip()
    desc = str(self.rem_desc_var.get() or '').strip()
    prod = None
    if codigo:
        prod = _rem_find_producto(self, codigo=codigo, descripcion='')
    if not prod and desc:
        prod = _rem_find_producto(self, codigo='', descripcion=desc)
    if not prod:
        return
    codigo_prod = str(prod.get('codigo_interno', '') or prod.get('codigo', '') or codigo).strip()
    desc_prod = str(prod.get('descripcion', '') or desc).strip()
    unidad_prod = _rem_producto_unidad(prod)
    try:
        if not codigo or source == 'descripcion':
            self.rem_codigo_var.set(codigo_prod)
    except Exception:
        pass
    try:
        if codigo:
            self.rem_desc_var.set(desc_prod)
        elif not desc:
            self.rem_desc_var.set(desc_prod)
    except Exception:
        pass
    try:
        unidad_actual = str(self.rem_unidad_var.get() or '').strip()
        if (not unidad_actual) or unidad_actual.upper() == 'UNIDAD':
            self.rem_unidad_var.set(unidad_prod)
    except Exception:
        pass
    if bool(self.rem_usa_precios_var.get()) and not str(self.rem_precio_var.get() or '').strip():
        precio = _rem_lookup_precio(self, prod, codigo=codigo_prod, descripcion=desc_prod)
        if precio > 0:
            self.rem_precio_var.set(str(round(precio, 2)))



def _rem_refrescar_items_tree(self):
    tree = getattr(self, 'rem_items_tree', None)
    if tree is None:
        return
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    sig = tuple(
        (
            str(row.get('fecha_entrega', '') or ''),
            str(row.get('codigo', '') or ''),
            str(row.get('descripcion', '') or ''),
            str(row.get('unidad', '') or ''),
            round(safe_float(row.get('cantidad', 0.0)), 6),
            round(safe_float(row.get('precio_unit', 0.0)), 6),
            round(safe_float(row.get('iva_pct', 0.0)), 6),
            bool(row.get('_saved', False)),
            round(safe_float(row.get('_pending_qty', 0.0)), 6),
        )
        for row in items
    )
    if getattr(self, '_rem_items_tree_sig', None) == sig:
        _rem_sync_edit_buttons(self)
        return
    try:
        self._rem_items_tree_sig = sig
    except Exception:
        pass
    rows = []
    for idx, row in enumerate(items):
        neto = safe_float(row.get('subtotal_neto', 0.0))
        iva_importe = safe_float(row.get('iva_importe', 0.0))
        total = safe_float(row.get('total', 0.0))
        rows.append((f'item_{idx}', (
            str(row.get('fecha_entrega', '') or ''),
            str(row.get('codigo', '') or ''),
            str(row.get('descripcion', '') or ''),
            str(row.get('unidad', '') or 'UNIDAD'),
            f"{safe_float(row.get('cantidad', 0.0)):.2f}",
            fmt_money_es(safe_float(row.get('precio_unit', 0.0))),
            _rem_fmt_iva_pct(row.get('iva_pct', 0.0)),
            fmt_money_es(neto),
            fmt_money_es(iva_importe),
            fmt_money_es(total),
            fmt_money_es(safe_float(row.get('stock_previo', 0.0))),
            fmt_money_es(safe_float(row.get('stock_resultante', 0.0))),
        )))
    _rem_tree_apply_rows(tree, rows)
    qty_total, subtotal_neto, iva_total, total_general = _rem_calc_amounts(items)
    try:
        self.rem_total_items_var.set(fmt_money_es(qty_total))
        self.rem_subtotal_var.set(fmt_money_es(subtotal_neto))
        self.rem_iva_total_var.set(fmt_money_es(iva_total))
        self.rem_total_var.set(fmt_money_es(total_general))
    except Exception:
        pass
    _rem_sync_edit_buttons(self)



def _rem_agregar_item(self):
    codigo = str(self.rem_codigo_var.get() or '').strip()
    descripcion = str(self.rem_desc_var.get() or '').strip()
    cantidad = safe_float(self.rem_cant_var.get())
    if cantidad <= 0:
        messagebox.showwarning('Remitos', 'Ingresá una cantidad mayor a 0.')
        return
    prod = _rem_find_producto(self, codigo=codigo, descripcion=descripcion)
    if prod:
        codigo_final = str(prod.get('codigo_interno', '') or prod.get('codigo', '') or codigo).strip()
        desc_final = str(prod.get('descripcion', '') or descripcion or codigo_final).strip()
        unidad = str(self.rem_unidad_var.get() or _rem_producto_unidad(prod) or 'UNIDAD').strip() or 'UNIDAD'
        producto_id = int(prod.get('id') or 0)
        stock_previo = safe_float(stock_get_actual(self, producto_id))
        stock_resultante = stock_previo - cantidad
        no_registrado = False
    else:
        codigo_final = str(codigo or '').strip()
        desc_final = str(descripcion or codigo_final or '').strip()
        if not desc_final:
            messagebox.showwarning('Remitos', 'Ingresá una descripción para el ítem manual.')
            return
        unidad = str(self.rem_unidad_var.get() or 'UNIDAD').strip() or 'UNIDAD'
        producto_id = 0
        stock_previo = 0.0
        stock_resultante = 0.0
        no_registrado = True
    precio_txt = str(self.rem_precio_var.get() or '').strip()
    precio_unit = 0.0
    if bool(self.rem_usa_precios_var.get()) or precio_txt:
        precio_unit = safe_float(precio_txt)
        if prod and abs(precio_unit) <= 0.0000001 and bool(self.rem_usa_precios_var.get()):
            precio_unit = _rem_lookup_precio(self, prod, codigo=codigo_final, descripcion=desc_final)
        if abs(precio_unit) > 0.0000001:
            try:
                self.rem_usa_precios_var.set(True)
            except Exception:
                pass
    iva_pct = _rem_safe_iva_pct(getattr(self, 'rem_iva_var', tk.StringVar(value='0')).get(), 0.0)
    row = {
        'producto_id': producto_id,
        'producto_no_registrado': no_registrado,
        'fecha_entrega': str(self.rem_fecha_var.get() or '').strip() or hoy_str(),
        'codigo': codigo_final,
        'descripcion': desc_final,
        'unidad': unidad,
        'cantidad': cantidad,
        'precio_unit': precio_unit,
        'iva_pct': iva_pct,
        'stock_previo': stock_previo,
        'stock_resultante': stock_resultante,
    }
    row = _rem_rebuild_item_amounts(row)
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    key = _rem_item_merge_key(row)
    merged = False
    for dst in items:
        if _rem_item_merge_key(dst) != key:
            continue
        dst['cantidad'] = round(abs(safe_float(dst.get('cantidad', 0.0))) + cantidad, 6)
        if bool(dst.get('_saved', False)):
            dst['_pending_qty'] = round(abs(safe_float(dst.get('_pending_qty', 0.0))) + cantidad, 6)
        fechas = list(dst.get('fechas_entrega') or [])
        fecha_txt = str(row.get('fecha_entrega', '') or '').strip()
        if fecha_txt and fecha_txt not in fechas:
            fechas.append(fecha_txt)
        dst['fechas_entrega'] = fechas
        if len(fechas) <= 1:
            dst['fecha_entrega'] = fechas[0] if fechas else fecha_txt
        else:
            dst['fecha_entrega'] = 'VARIAS'
        _rem_rebuild_item_amounts(dst)
        merged = True
        break
    if not merged:
        items.append(row)
    self.rem_items_actuales = items
    self.rem_codigo_var.set('')
    self.rem_desc_var.set('')
    self.rem_unidad_var.set('UNIDAD')
    self.rem_cant_var.set('1')
    if not bool(self.rem_usa_precios_var.get()):
        self.rem_precio_var.set('')
    _rem_refrescar_items_tree(self)
    _rem_refrescar_combo_abiertos(self)
    _rem_clear_item_edit(self)


def _rem_quitar_item(self):
    idx = _rem_selected_item_index(self)
    if idx < 0:
        messagebox.showwarning('Remitos', 'Seleccioná un ítem para quitar.')
        return
    items = list(getattr(self, 'rem_items_actuales', []) or [])
    if idx >= len(items):
        return
    row = items[idx]
    if bool(row.get('_saved', False)):
        desc = str(row.get('descripcion', '') or row.get('codigo', '') or 'la línea seleccionada')
        if not messagebox.askyesno('Remitos', f'¿Quitar del remito abierto el ítem guardado?\n\n{desc}\n\nAl guardar el remito se recalculará stock, PDF y cuenta corriente si corresponde.'):
            return
        del items[idx]
    else:
        del items[idx]
    self.rem_items_actuales = items
    _rem_refrescar_items_tree(self)
    _rem_refrescar_combo_abiertos(self)


def _rem_validate_context(self) -> tuple[dict | None, str, str]:
    manual = bool(self.rem_cliente_manual_var.get())
    if manual:
        nombre = str(self.rem_manual_nombre_var.get() or '').strip()
        if not nombre:
            raise ValueError('Ingresá el nombre del cliente casual/manual.')
        return ({
            'nombre': nombre,
            'cuit': str(self.rem_manual_cuit_var.get() or '').strip(),
            'telefono': str(self.rem_manual_tel_var.get() or '').strip(),
            'direccion': str(self.rem_manual_dir_var.get() or '').strip(),
        }, '', 'manual')
    key = _rem_get_selected_key(self)
    cliente = _rem_cliente_find_by_key(self, key)
    if not isinstance(cliente, dict):
        raise ValueError('Seleccioná un cliente de la lista o activá cliente manual/casual.')
    origen = 'consumidor_final' if key == REM_CONSUMIDOR_FINAL_KEY else 'cliente'
    return (cliente, key, origen)


def _rem_generar_pdf(self, remito: dict, path: str) -> str:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    from reportlab.lib.utils import ImageReader
    from xml.sax.saxutils import escape

    def _img_fit(path_img: str, max_w: float, max_h: float):
        try:
            if not path_img or not os.path.exists(path_img):
                return ''
            ir = ImageReader(path_img)
            iw, ih = ir.getSize()
            if not iw or not ih:
                return ''
            scale = min(float(max_w) / float(iw), float(max_h) / float(ih))
            return Image(path_img, width=float(iw) * scale, height=float(ih) * scale)
        except Exception:
            return ''

    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=12*mm, rightMargin=12*mm, topMargin=10*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    st_title = ParagraphStyle('rem_title', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=16, leading=18, textColor=colors.HexColor('#1f2d3d'), spaceAfter=4)
    st_sub = ParagraphStyle('rem_sub', parent=styles['Normal'], fontName='Helvetica', fontSize=8.8, leading=11, textColor=colors.HexColor('#4a5663'))
    st_label = ParagraphStyle('rem_label', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.6, leading=10, textColor=colors.HexColor('#304050'))
    st_val = ParagraphStyle('rem_val', parent=styles['Normal'], fontName='Helvetica', fontSize=8.6, leading=10, textColor=colors.black)
    st_note = ParagraphStyle('rem_note', parent=styles['Normal'], fontName='Helvetica', fontSize=8, leading=10, textColor=colors.HexColor('#5b6770'))

    empresa_html = '<br/>'.join(escape(str(x or '')) for x in list(cfg.EMPRESA_LINEAS or []))
    numero = escape(str(remito.get('numero', '') or ''))
    modo = escape(str(remito.get('modo', '') or ''))
    fecha_apertura = escape(str(remito.get("fecha_apertura", remito.get("fecha", "")) or ""))
    fecha_ult = escape(str(remito.get("fecha_ultima_entrega", remito.get("fecha", "")) or ""))
    fecha_cierre = escape(str(remito.get("fecha_cierre", "") or ""))
    estado = escape(str(remito.get("estado", "EMITIDO") or "EMITIDO"))
    mostrar_precios = bool(remito.get('mostrar_precios_pdf', False))
    items = list(remito.get('items') or [])
    qty_total, subtotal_neto_total, iva_total_doc, total_general = _rem_calc_amounts(items)

    def _build_header(copy_label: str):
        logo_v = _img_fit(cfg.ruta_recurso(cfg.LOGO_ARCHIVO), 56*mm, 20*mm)
        logo_d = _img_fit(cfg.ruta_recurso('delaval.png'), 44*mm, 11*mm)
        logos = []
        if logo_v:
            logos.append([logo_v])
        if logo_d:
            logos.append([logo_d])
        logos_tbl = Table(logos if logos else [['']], colWidths=[58*mm])
        logos_tbl.setStyle(TableStyle([
            ('LEFTPADDING', (0,0), (-1,-1), 0),
            ('RIGHTPADDING', (0,0), (-1,-1), 0),
            ('TOPPADDING', (0,0), (-1,-1), 0),
            ('BOTTOMPADDING', (0,0), (-1,-1), 2),
        ]))
        header_right = [
            Paragraph('REMITO', st_title),
            Paragraph(f'<b>Copia:</b> {escape(copy_label)}', st_sub),
            Paragraph(f'<b>Número:</b> {numero}', st_sub),
            Paragraph(f'<b>Desde:</b> {fecha_apertura}', st_sub),
            Paragraph(f'<b>Última entrega:</b> {fecha_ult}', st_sub),
            Paragraph(f'<b>Tipo:</b> {modo}', st_sub),
            Paragraph(f'<b>Estado:</b> {estado}', st_sub),
        ]
        if fecha_cierre:
            header_right.append(Paragraph(f'<b>Cierre:</b> {fecha_cierre}', st_sub))
        header = Table([[logos_tbl, Paragraph(empresa_html, st_sub), header_right]], colWidths=[60*mm, 72*mm, 45*mm])
        header.setStyle(TableStyle([
            ('BOX', (0,0), (-1,-1), 0.7, colors.HexColor('#d8dee6')),
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('BACKGROUND', (0,0), (-1,-1), colors.white),
            ('LEFTPADDING', (0,0), (-1,-1), 8),
            ('RIGHTPADDING', (0,0), (-1,-1), 8),
            ('TOPPADDING', (0,0), (-1,-1), 8),
            ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ]))
        return header

    cliente_lines = [
        ['Cliente', str(remito.get('cliente_nombre', '') or '')],
        ['CUIT', str(remito.get('cliente_cuit', '') or '-')],
        ['Teléfono', str(remito.get('cliente_telefono', '') or '-')],
        ['Dirección', str(remito.get('cliente_direccion', '') or '-')],
        ['Observaciones', str(remito.get('observaciones', '') or '-')],
    ]
    cliente_data = []
    for label, value in cliente_lines:
        cliente_data.append([Paragraph(label, st_label), Paragraph(escape(value or '-'), st_val)])
    cliente_tbl = Table(cliente_data, colWidths=[28*mm, 149*mm])
    cliente_tbl.setStyle(TableStyle([
        ('BOX', (0,0), (-1,-1), 0.7, colors.HexColor('#d8dee6')),
        ('LINEBELOW', (0,0), (-1,-2), 0.25, colors.HexColor('#e8edf3')),
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#f7f9fb')),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
    ]))

    if mostrar_precios:
        data = [[Paragraph('<b>Fecha</b>', st_sub), Paragraph('<b>Código</b>', st_sub), Paragraph('<b>Descripción</b>', st_sub), Paragraph('<b>Unidad</b>', st_sub), Paragraph('<b>Cant.</b>', st_sub), Paragraph('<b>Precio unit.</b>', st_sub), Paragraph('<b>IVA%</b>', st_sub), Paragraph('<b>Total c/IVA</b>', st_sub)]]
        col_widths = [17*mm, 19*mm, 47*mm, 20*mm, 12*mm, 20*mm, 13*mm, 29*mm]
        for it in items:
            neto = safe_float(it.get('subtotal_neto', 0.0))
            iva_importe = safe_float(it.get('iva_importe', 0.0))
            total = safe_float(it.get('total', neto + iva_importe))
            data.append([
                Paragraph(escape(str(it.get('fecha_entrega', '') or remito.get('fecha', '') or '')), st_val),
                Paragraph(escape(str(it.get('codigo', '') or '')), st_val),
                Paragraph(escape(str(it.get('descripcion', '') or '')), st_val),
                Paragraph(escape(str(it.get('unidad', '') or 'UNIDAD')), st_val),
                Paragraph(fmt_money_es(safe_float(it.get('cantidad', 0.0))), st_val),
                Paragraph(fmt_money_es(safe_float(it.get('precio_unit', 0.0))), st_val),
                Paragraph(_rem_fmt_iva_pct(it.get('iva_pct', 0.0)), st_val),
                Paragraph(fmt_money_es(total), st_val),
            ])
    else:
        data = [[Paragraph('<b>Fecha</b>', st_sub), Paragraph('<b>Código</b>', st_sub), Paragraph('<b>Descripción</b>', st_sub), Paragraph('<b>Unidad</b>', st_sub), Paragraph('<b>Cant.</b>', st_sub)]]
        col_widths = [22*mm, 24*mm, 88*mm, 25*mm, 20*mm]
        for it in items:
            data.append([
                Paragraph(escape(str(it.get('fecha_entrega', '') or remito.get('fecha', '') or '')), st_val),
                Paragraph(escape(str(it.get('codigo', '') or '')), st_val),
                Paragraph(escape(str(it.get('descripcion', '') or '')), st_val),
                Paragraph(escape(str(it.get('unidad', '') or 'UNIDAD')), st_val),
                Paragraph(fmt_money_es(safe_float(it.get('cantidad', 0.0))), st_val),
            ])
    tbl = Table(data, colWidths=col_widths, repeatRows=1)
    style_cmds = [
        ('BOX', (0,0), (-1,-1), 0.7, colors.HexColor('#d8dee6')),
        ('GRID', (0,0), (-1,-1), 0.25, colors.HexColor('#e8edf3')),
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#f2f5f9')),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
    ]
    for idx in range(1, len(data)):
        if idx % 2 == 0:
            style_cmds.append(('BACKGROUND', (0, idx), (-1, idx), colors.HexColor('#fbfcfe')))
    tbl.setStyle(TableStyle(style_cmds))

    def _build_story(copy_label: str):
        story = [_build_header(copy_label), Spacer(1, 6*mm), cliente_tbl, Spacer(1, 5*mm), tbl, Spacer(1, 4*mm)]
        if mostrar_precios:
            resumen = Table([
                [Paragraph('<b>Cantidad total</b>', st_sub), Paragraph(fmt_money_es(qty_total), st_val)],
                [Paragraph('<b>Subtotal neto</b>', st_sub), Paragraph(fmt_money_es(subtotal_neto_total), st_val)],
                [Paragraph('<b>IVA</b>', st_sub), Paragraph(fmt_money_es(iva_total_doc), st_val)],
                [Paragraph('<b>Total valorizado</b>', st_sub), Paragraph(fmt_money_es(total_general), st_val)],
            ], colWidths=[36*mm, 30*mm])
            resumen.setStyle(TableStyle([
                ('BOX', (0,0), (-1,-1), 0.7, colors.HexColor('#d8dee6')),
                ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#f7f9fb')),
                ('LEFTPADDING', (0,0), (-1,-1), 6),
                ('RIGHTPADDING', (0,0), (-1,-1), 6),
                ('TOPPADDING', (0,0), (-1,-1), 5),
                ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ]))
            story.append(resumen)
            story.append(Spacer(1, 3*mm))
        if bool(remito.get('pdf_incluir_historial_entregas', True)):
            entregas = _rem_get_entregas_historial(remito)
            if entregas:
                story.append(Paragraph('<b>Historial de entregas</b>', st_label))
                story.append(Spacer(1, 2*mm))
                entregas_data = [[Paragraph('<b>Fecha</b>', st_sub), Paragraph('<b>Hora</b>', st_sub), Paragraph('<b>Usuario</b>', st_sub), Paragraph('<b>Tipo</b>', st_sub), Paragraph('<b>Cant.</b>', st_sub), Paragraph('<b>Detalle agregado</b>', st_sub)]]
                for entrega in list(reversed(entregas)):
                    entregas_data.append([
                        Paragraph(escape(str(entrega.get('fecha', '') or '')), st_val),
                        Paragraph(escape(str(entrega.get('hora', '') or '')), st_val),
                        Paragraph(escape(str(entrega.get('usuario', '') or '')), st_val),
                        Paragraph(escape(str(entrega.get('origen', '') or '')), st_val),
                        Paragraph(fmt_money_es(safe_float(entrega.get('cantidad_total', 0.0))), st_val),
                        Paragraph(escape(_rem_entrega_detalle_resumen(entrega, max_items=8)), st_val),
                    ])
                entregas_tbl = Table(entregas_data, colWidths=[17*mm, 16*mm, 28*mm, 18*mm, 18*mm, 80*mm], repeatRows=1)
                ent_style = [
                    ('BOX', (0,0), (-1,-1), 0.7, colors.HexColor('#d8dee6')),
                    ('GRID', (0,0), (-1,-1), 0.25, colors.HexColor('#e8edf3')),
                    ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#f2f5f9')),
                    ('VALIGN', (0,0), (-1,-1), 'TOP'),
                    ('LEFTPADDING', (0,0), (-1,-1), 5),
                    ('RIGHTPADDING', (0,0), (-1,-1), 5),
                    ('TOPPADDING', (0,0), (-1,-1), 4),
                    ('BOTTOMPADDING', (0,0), (-1,-1), 4),
                ]
                for idx_ent in range(1, len(entregas_data)):
                    if idx_ent % 2 == 0:
                        ent_style.append(('BACKGROUND', (0, idx_ent), (-1, idx_ent), colors.HexColor('#fbfcfe')))
                entregas_tbl.setStyle(TableStyle(ent_style))
                story.append(entregas_tbl)
                story.append(Spacer(1, 3*mm))
        story.append(Paragraph('Documento interno de entrega / remito. No reemplaza comprobante fiscal.', st_note))
        return story

    story = []
    for idx, copy_label in enumerate(('ORIGINAL', 'DUPLICADO')):
        if idx:
            story.append(PageBreak())
        story.extend(_build_story(copy_label))
    doc.build(story)
    return path


def _rem_ctacte_obj(self, cliente_key: str) -> dict:
    if callable(getattr(self, '_res_get_obj', None)):
        return self._res_get_obj(cliente_key)
    self.resumenes.setdefault('_meta', {}).setdefault('next_item_id', 1)
    self.resumenes.setdefault('clientes', {})
    obj = self.resumenes['clientes'].setdefault(cliente_key, {'saldo_base': 0.0, 'iva_pct': 0.0, 'items': [], 'stmts': []})
    obj.setdefault('items', [])
    obj.setdefault('stmts', [])
    obj.setdefault('saldo_base', 0.0)
    obj.setdefault('iva_pct', 0.0)
    return obj


def _rem_ctacte_sync(self, cliente_key: str, numero: str, fecha: str, rem_id: int, total_val: float, existing_ids: list[int] | None = None) -> list[int]:
    if total_val <= 0:
        raise ValueError('El remito a cuenta corriente necesita importe valorizado mayor a 0.')
    obj = _rem_ctacte_obj(self, cliente_key)
    items = obj.setdefault('items', [])
    if existing_ids:
        for item_id in list(existing_ids or []):
            for row in items:
                try:
                    if int(row.get('id') or 0) != int(item_id or 0):
                        continue
                except Exception:
                    continue
                if row.get('paid') or row.get('linked_recibo'):
                    raise ValueError('No se puede modificar este remito porque su movimiento en cuenta corriente ya fue pagado o vinculado a un recibo.')
                row.update({
                    'orden': numero,
                    'factura': 'REMITO',
                    'fecha': fecha,
                    'monto': float(total_val),
                    'iva_pct': 0.0,
                    'paid': False,
                    'stmt_num': row.get('stmt_num'),
                    'auto_remito': True,
                    'origen_tipo': 'REMITO',
                    'origen_remito_id': rem_id,
                    'total_factura': float(total_val),
                    'linked_recibo': row.get('linked_recibo'),
                })
                return list(existing_ids or [])
    meta_res = self.resumenes.setdefault('_meta', {})
    meta_res.setdefault('next_item_id', 1)
    item_id = int(meta_res.get('next_item_id', 1) or 1)
    meta_res['next_item_id'] = item_id + 1
    items.append({
        'id': item_id,
        'orden': numero,
        'factura': 'REMITO',
        'fecha': fecha,
        'monto': float(total_val),
        'iva_pct': 0.0,
        'paid': False,
        'stmt_num': None,
        'auto_remito': True,
        'origen_tipo': 'REMITO',
        'origen_remito_id': rem_id,
        'total_factura': float(total_val),
        'linked_recibo': None,
    })
    return list(existing_ids or []) + [item_id]


def _rem_registrar_pdf_generado(self, record: dict, pdf_path: str):
    try:
        register_generated_file(
            self,
            file_path=pdf_path,
            kind='pdf',
            tipo_documento='REMITO',
            tipo_carpeta='REMITOS',
            coleccion_origen='remitos',
            entidad=str(record.get('cliente_nombre', '') or ''),
            entidad_tipo='cliente',
            fecha_documento=str(record.get('fecha_ultima_entrega', '') or record.get('fecha', '') or ''),
            numero_documento=str(record.get('numero', '') or ''),
            metadata_extra={'total': safe_float(record.get('total', 0.0)), 'items': len(list(record.get('items') or [])), 'modo': str(record.get('modo', '') or ''), 'estado': str(record.get('estado', '') or '')},
        )
    except Exception:
        pass


def _rem_revert_ctacte_if_needed(self, row: dict):
    if not isinstance(row, dict):
        return
    if bool(row.get('ctacte_revertido', False)):
        return
    cliente_key = str(row.get('cliente_key', '') or '').strip()
    if not cliente_key:
        row['ctacte_revertido'] = True
        row['ctacte_item_ids'] = []
        return
    item_ids = [int(x) for x in list(row.get('ctacte_item_ids') or []) if int(x or 0) > 0]
    if not item_ids:
        row['ctacte_revertido'] = True
        return
    obj = _rem_ctacte_obj(self, cliente_key)
    items = list(obj.setdefault('items', []))
    for item_id in item_ids:
        for it in items:
            try:
                if int(it.get('id') or 0) != int(item_id):
                    continue
            except Exception:
                continue
            if bool(it.get('paid')) or bool(it.get('linked_recibo')):
                raise ValueError('No se puede anular o eliminar este remito porque ya tiene movimiento aplicado en cuenta corriente/recibos.')
    obj['items'] = [it for it in items if int(it.get('id') or 0) not in set(item_ids)]
    row['ctacte_revertido'] = True
    row['ctacte_item_ids'] = []


def _rem_revert_stock_if_needed(self, row: dict):
    if not isinstance(row, dict):
        return
    if bool(row.get('stock_revertido', False)):
        return
    stock_root = _stock_ensure_root(self)
    movs = list(stock_root.get('movs') or [])
    stock_ids = [int(x) for x in list(row.get('stock_mov_ids') or []) if int(x or 0) > 0]
    if not stock_ids:
        row['stock_revertido'] = True
        return
    afectados = set()
    for mv in movs:
        try:
            if int(mv.get('id') or 0) in stock_ids:
                pid = int(mv.get('producto_id') or 0)
                if pid > 0:
                    afectados.add(pid)
        except Exception:
            continue
    for it in list(row.get('items') or []):
        try:
            pid = int(it.get('producto_id') or 0)
            if pid > 0:
                afectados.add(pid)
        except Exception:
            pass
    stock_root['movs'] = [mv for mv in movs if int(mv.get('id') or 0) not in set(stock_ids)]
    for pid in sorted(afectados):
        _stock_recalcular_producto(self, pid)
    _rem_schedule_cost_refresh(self, reason='revert_stock_remito')
    row['stock_revertido'] = True
    row['stock_mov_ids'] = []


def _rem_revert_record_effects(self, row: dict):
    _rem_revert_ctacte_if_needed(self, row)
    _rem_revert_stock_if_needed(self, row)


def _fac_hist_popup_remitos(self, event=None):
    tree = getattr(self, 'fac_hist_tree', None)
    if tree is None or event is None:
        return
    try:
        iid = tree.identify_row(event.y)
        if iid:
            tree.selection_set(iid)
            tree.focus(iid)
    except Exception:
        pass
    rec = None
    try:
        rec = self._fac_hist_selected_record() if hasattr(self, '_fac_hist_selected_record') else None
    except Exception:
        rec = None
    state = 'normal' if isinstance(rec, dict) else 'disabled'
    label_delete = 'Eliminar factura'
    if isinstance(rec, dict) and int(rec.get('origen_remito_id', 0) or 0) > 0:
        label_delete = 'Eliminar factura y remito vinculado'
    menu = tk.Menu(tree, tearoff=0)
    menu.add_command(label='Abrir PDF', command=lambda: self._fac_open_selected(), state=state)
    menu.add_command(label='Reimprimir PDF', command=lambda: self._fac_reimprimir_selected_pdf(), state=state)
    menu.add_command(label='Enviar...', command=lambda: self._fac_send_selected(), state=state)
    menu.add_command(label='Imprimir', command=lambda: self._fac_print_selected(), state=state)
    menu.add_separator()
    menu.add_command(label=label_delete, command=lambda: _fac_eliminar_factura_seleccionada(self), state=state)
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()
        except Exception:
            pass


def _fac_factura_remove_ctacte_effects(self, rec: dict) -> tuple[str, bool]:
    rec = rec if isinstance(rec, dict) else {}
    try:
        rec_id = int(rec.get('id') or 0)
    except Exception:
        rec_id = 0
    cuit_norm = solo_digitos(str(rec.get('cuit', '') or ((rec.get('cliente_snapshot') or {}).get('cuit', '')) or ''))
    if rec_id <= 0 or not cuit_norm:
        return '', False
    venta = rec.get('venta') if isinstance(rec.get('venta'), dict) else {}
    try:
        ctacte_item_id = int(venta.get('ctacte_item_id', 0) or 0)
    except Exception:
        ctacte_item_id = 0
    obj = (((getattr(self, 'resumenes', {}) or {}).get('clientes', {}) or {}).get(cuit_norm) or {})
    if not isinstance(obj, dict):
        return cuit_norm, False
    items = list(obj.get('items') or [])
    ids_to_remove = set()
    for it in items:
        try:
            iid = int(it.get('id') or 0)
        except Exception:
            iid = 0
        try:
            origen_id = int(it.get('origen_factura_id', 0) or 0)
        except Exception:
            origen_id = 0
        if (ctacte_item_id > 0 and iid == ctacte_item_id) or (rec_id > 0 and origen_id == rec_id):
            if bool(it.get('paid')) or bool(it.get('linked_recibo')):
                raise ValueError('No se puede eliminar la factura porque ya tiene movimiento aplicado en cuenta corriente/recibos.')
            if iid > 0:
                ids_to_remove.add(iid)
    if not ids_to_remove:
        return cuit_norm, False
    obj['items'] = [it for it in items if int(it.get('id') or 0) not in ids_to_remove]
    return cuit_norm, True


def _fac_factura_remove_caja_effects(self, rec: dict) -> bool:
    rec = rec if isinstance(rec, dict) else {}
    venta = rec.get('venta') if isinstance(rec.get('venta'), dict) else {}
    try:
        caja_mov_id = int(venta.get('caja_mov_id', 0) or 0)
    except Exception:
        caja_mov_id = 0
    caja_ref = str(venta.get('caja_ref', '') or '').strip()
    root = getattr(self, 'caja', None)
    if not isinstance(root, dict):
        return False
    movs = list(root.get('movs') or [])
    restantes = []
    removed = False
    for mv in movs:
        quitar = False
        try:
            if caja_mov_id > 0 and int(mv.get('id') or 0) == caja_mov_id:
                quitar = True
        except Exception:
            pass
        if not quitar and caja_ref and str(mv.get('ref', '') or '').strip() == caja_ref:
            quitar = True
        if quitar:
            removed = True
            continue
        restantes.append(mv)
    if removed:
        root['movs'] = restantes
    return removed


def _fac_factura_remove_stock_effects(self, rec: dict) -> bool:
    rec = rec if isinstance(rec, dict) else {}
    try:
        rec_id = int(rec.get('id') or 0)
    except Exception:
        rec_id = 0
    if rec_id <= 0:
        return False
    root = _stock_ensure_root(self)
    movs = list(root.get('movs') or [])
    ids_validos = {f"{rec_id}:{idx}" for idx, _ in enumerate(list(rec.get('items') or []))}
    if not ids_validos:
        return False
    restantes = []
    afectados = set()
    removed = False
    for mv in movs:
        tipo = str(mv.get('origen_tipo', '') or '').strip().upper()
        origen_id = str(mv.get('origen_id', '') or '')
        if tipo == 'FACTURA' and origen_id in ids_validos:
            removed = True
            try:
                pid = int(mv.get('producto_id') or 0)
                if pid > 0:
                    afectados.add(pid)
            except Exception:
                pass
            continue
        restantes.append(mv)
    if not removed:
        return False
    root['movs'] = restantes
    for pid in sorted(afectados):
        _stock_recalcular_producto(self, pid)
    _rem_schedule_cost_refresh(self, reason='factura_remove_stock')
    return True


def _fac_remove_record_from_collection(self, rec: dict) -> bool:
    rec = rec if isinstance(rec, dict) else {}
    try:
        rec_id = int(rec.get('id') or 0)
    except Exception:
        rec_id = 0
    if rec_id <= 0:
        return False
    root = getattr(self, 'facturas', None)
    if not isinstance(root, dict):
        return False
    removed = False
    cf_rows = list(root.get('consumidor_final', []) or [])
    nuevos_cf = []
    for row in cf_rows:
        try:
            if int((row or {}).get('id') or 0) == rec_id:
                removed = True
                continue
        except Exception:
            pass
        nuevos_cf.append(row)
    if removed:
        root['consumidor_final'] = nuevos_cf
    clientes = dict(root.get('clientes', {}) or {})
    for key, rows in list(clientes.items()):
        nuevos = []
        cambio = False
        for row in list(rows or []):
            try:
                if int((row or {}).get('id') or 0) == rec_id:
                    removed = True
                    cambio = True
                    continue
            except Exception:
                pass
            nuevos.append(row)
        if cambio:
            clientes[key] = nuevos
    root['clientes'] = clientes
    return removed


def _fac_eliminar_factura_seleccionada(self):
    rec = self._fac_hist_selected_record() if hasattr(self, '_fac_hist_selected_record') else None
    if not isinstance(rec, dict):
        messagebox.showwarning('Facturación', 'Seleccioná una factura para eliminar.')
        return
    tipo = str(rec.get('tipo', '') or '').strip()
    pv = str(rec.get('pto_vta', '') or '').strip()
    nro = str(rec.get('nro', '') or '').strip()
    numero = ' '.join([x for x in [tipo, f'{pv}-{nro}' if (pv or nro) else ''] if x]).strip() or f"ID {int(rec.get('id', 0) or 0)}"
    remito_row = _rem_find_record_by_id(self, int(rec.get('origen_remito_id', 0) or 0))
    mensaje = f'¿Eliminar la factura {numero}?'
    if isinstance(remito_row, dict):
        mensaje += f"\n\nTambién se eliminará el remito vinculado {str(remito_row.get('numero', '') or '')} y se recalculará el stock."
    mensaje += '\n\nEsta acción no se puede deshacer.'
    if not messagebox.askyesno('Facturación', mensaje):
        return

    facturas_snapshot = _snapshot_attr(self, 'facturas')
    stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
    productos_snapshot = _snapshot_attr(self, 'productos')
    resumenes_snapshot = _snapshot_attr(self, 'resumenes')
    caja_snapshot = _snapshot_attr(self, 'caja')
    remitos_snapshot = _snapshot_attr(self, 'remitos')

    factura_pdf_path = str(rec.get('pdf_path', '') or '').strip()
    remito_pdf_path = str((remito_row or {}).get('pdf_path', '') or '').strip()
    warning_files = []
    resumenes_afectados = set()

    try:
        cuit_cta, ctacte_changed = _fac_factura_remove_ctacte_effects(self, rec)
        if cuit_cta and ctacte_changed:
            resumenes_afectados.add(cuit_cta)
        caja_changed = _fac_factura_remove_caja_effects(self, rec)
        stock_changed = _fac_factura_remove_stock_effects(self, rec)
        remitos_changed = False
        if isinstance(remito_row, dict):
            cliente_key = str(remito_row.get('cliente_key', '') or '').strip()
            _rem_revert_record_effects(self, remito_row)
            root_rem = _rem_ensure_root(self)
            root_rem['items'] = [row for row in list(root_rem.get('items') or []) if int(row.get('id') or 0) != int(remito_row.get('id') or 0)]
            remitos_changed = True
            stock_changed = True
            if cliente_key:
                resumenes_afectados.add(cliente_key)
        removed = _fac_remove_record_from_collection(self, rec)
        if not removed:
            raise ValueError('La factura seleccionada ya no existe en la colección de facturas.')

        payloads = {'facturas': self.facturas}
        if stock_changed:
            payloads['stock_movimientos'] = self.stock_movimientos
            payloads['productos'] = self.productos
        if caja_changed:
            payloads['caja'] = self.caja
        if resumenes_afectados:
            if len(resumenes_afectados) == 1:
                payloads['resumenes'] = _collection_payload_for_persist(self, 'resumenes', next(iter(resumenes_afectados)))
            else:
                payloads['resumenes'] = self.resumenes
        if remitos_changed:
            payloads['remitos'] = self.remitos
        _rem_persist_payloads(self, payloads)
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
    except Exception as exc:
        self.facturas = facturas_snapshot
        self.stock_movimientos = stock_snapshot
        self.productos = productos_snapshot
        self.resumenes = resumenes_snapshot
        self.caja = caja_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        messagebox.showerror('Facturación', f'No se pudo eliminar la factura.\n\n{exc}')
        return

    for path_txt, label in [(factura_pdf_path, 'factura'), (remito_pdf_path, 'remito')]:
        try:
            if path_txt:
                _rem_delete_pdf_file(path_txt)
        except Exception as exc:
            warning_files.append(f'No se pudo eliminar el PDF del {label}: {exc}')

    try:
        ctx = _rem_factura_context_get(self)
        if ctx and int(ctx.get('remito_id', 0) or 0) == int(rec.get('origen_remito_id', 0) or 0):
            _rem_clear_factura_context(self)
    except Exception:
        pass

    try:
        _refresh_ui_domains(self, 'facturacion', 'productos', 'caja')
    except Exception:
        pass
    try:
        self._rem_refrescar_combo_abiertos()
        self._rem_refrescar_lista_hist_clientes()
        self._rem_hist_refrescar()
    except Exception:
        pass
    try:
        if resumenes_afectados and hasattr(self, '_res_refresh_all'):
            self._res_refresh_all()
    except Exception:
        pass

    msg = 'Factura eliminada correctamente.'
    if isinstance(remito_row, dict):
        msg += '\nTambién se eliminó el remito vinculado y se recalculó el stock.'
    if warning_files:
        msg += '\n\n' + '\n'.join(warning_files)
    messagebox.showinfo('Facturación', msg)


def _rem_factura_context_get(self) -> dict:
    ctx = getattr(self, '_fac_origen_remito_ctx', None)
    return dict(ctx) if isinstance(ctx, dict) else {}


def _rem_factura_context_remitos(ctx: dict | None) -> list[dict]:
    """Normaliza el vínculo Facturación / Remitos.

    Versiones anteriores guardaban un solo remito en claves planas
    (remito_id/numero). Desde V118ZZJ se permiten varios remitos en una
    misma factura y también mezclar con ítems manuales u órdenes de servicio.
    """
    ctx = ctx if isinstance(ctx, dict) else {}
    out: list[dict] = []
    raw = ctx.get('remitos')
    if isinstance(raw, list):
        for row in raw:
            if not isinstance(row, dict):
                continue
            try:
                rid = int(row.get('remito_id') or row.get('id') or 0)
            except Exception:
                rid = 0
            if rid <= 0:
                continue
            out.append({
                'remito_id': rid,
                'numero': str(row.get('numero', '') or '').strip(),
                'cliente': str(row.get('cliente', '') or row.get('detalle', '') or '').strip(),
                'modo': str(row.get('modo', '') or '').strip(),
            })
    else:
        try:
            rid = int(ctx.get('remito_id') or 0)
        except Exception:
            rid = 0
        if rid > 0:
            out.append({
                'remito_id': rid,
                'numero': str(ctx.get('numero', '') or '').strip(),
                'cliente': str(ctx.get('cliente', '') or ctx.get('detalle', '') or '').strip(),
                'modo': str(ctx.get('modo', '') or '').strip(),
            })
    seen: set[int] = set()
    clean: list[dict] = []
    for row in out:
        try:
            rid = int(row.get('remito_id') or 0)
        except Exception:
            rid = 0
        if rid <= 0 or rid in seen:
            continue
        seen.add(rid)
        clean.append(row)
    return clean


def _rem_factura_context_add_remito(ctx: dict | None, row: dict) -> dict:
    ctx = ctx if isinstance(ctx, dict) else {}
    remitos = _rem_factura_context_remitos(ctx)
    try:
        rid = int((row or {}).get('id') or 0)
    except Exception:
        rid = 0
    if rid > 0 and rid not in {int(r.get('remito_id') or 0) for r in remitos}:
        remitos.append({
            'remito_id': rid,
            'numero': str((row or {}).get('numero', '') or '').strip(),
            'cliente': str((row or {}).get('cliente_nombre', '') or '').strip(),
            'modo': str((row or {}).get('modo', '') or '').strip(),
        })
    numeros = [str(r.get('numero', '') or '').strip() for r in remitos if str(r.get('numero', '') or '').strip()]
    ids = [int(r.get('remito_id') or 0) for r in remitos if int(r.get('remito_id') or 0) > 0]
    modos = [str(r.get('modo', '') or '').strip() for r in remitos if str(r.get('modo', '') or '').strip()]
    cliente = ''
    for r in remitos:
        cliente = str(r.get('cliente', '') or '').strip()
        if cliente:
            break
    return {
        'remitos': remitos,
        'remito_ids': ids,
        'numeros': numeros,
        'modos': modos,
        'cliente': cliente,
        # Compatibilidad visual con V118ZZA/V118ZZI.
        'remito_id': ids[0] if len(ids) == 1 else 0,
        'numero': ', '.join(numeros),
        'detalle': cliente,
        'modo': modos[0] if len(set(modos)) == 1 and modos else '',
    }


def _rem_facturacion_preparacion_snapshot(self) -> dict:
    """Guarda el estado de una factura en preparación antes de tocar la pestaña.

    Al traer remitos desde Historial no se debe reiniciar Facturación si ya hay
    ítems cargados manualmente, desde órdenes de servicio o desde otros remitos.
    """
    snap: dict = {}
    try:
        snap['fac_items'] = copy.deepcopy(list(getattr(self, 'fac_items', []) or []))
    except Exception:
        snap['fac_items'] = []
    for attr in ('_fac_origen_orden_servicio_ctx', '_fac_origen_remito_ctx'):
        try:
            val = getattr(self, attr, None)
            snap[attr] = copy.deepcopy(val) if isinstance(val, dict) else None
        except Exception:
            snap[attr] = None
    vars_map = {}
    for name in (
        'fac_sel_var', 'fac_fecha_var', 'fac_concepto_var', 'fac_cond_venta_var',
        'fac_iva_var', 'fac_impactar_ctacte_var', 'fac_impactar_caja_var',
        'fac_periodo_desde_var', 'fac_periodo_hasta_var', 'fac_vto_pago_var',
    ):
        try:
            var = getattr(self, name, None)
            if var is not None and hasattr(var, 'get'):
                vars_map[name] = var.get()
        except Exception:
            pass
    snap['vars'] = vars_map
    try:
        snap['tab_armada'] = bool(getattr(self, 'fac_tab_emit', None) is not None and getattr(self, 'fac_items_lf', None) is not None)
    except Exception:
        snap['tab_armada'] = False
    return snap


def _rem_facturacion_snapshot_tiene_contenido(snap: dict | None) -> bool:
    if not isinstance(snap, dict):
        return False
    try:
        if list(snap.get('fac_items') or []):
            return True
    except Exception:
        pass
    for attr in ('_fac_origen_orden_servicio_ctx', '_fac_origen_remito_ctx'):
        val = snap.get(attr)
        if isinstance(val, dict) and val:
            return True
    return False


def _rem_facturacion_restaurar_snapshot(self, snap: dict | None, *, force: bool = False) -> None:
    if not isinstance(snap, dict):
        return
    if not force and not _rem_facturacion_snapshot_tiene_contenido(snap):
        return
    try:
        self.fac_items = copy.deepcopy(list(snap.get('fac_items') or []))
    except Exception:
        pass
    for attr in ('_fac_origen_orden_servicio_ctx', '_fac_origen_remito_ctx'):
        try:
            val = snap.get(attr)
            if isinstance(val, dict):
                setattr(self, attr, copy.deepcopy(val))
            elif force:
                setattr(self, attr, {})
        except Exception:
            pass
    for name, value in dict(snap.get('vars') or {}).items():
        try:
            var = getattr(self, name, None)
            if var is not None and hasattr(var, 'set'):
                var.set(value)
        except Exception:
            pass
    try:
        if hasattr(self, '_fac_refresh_items'):
            self._fac_refresh_items()
    except Exception:
        pass
    try:
        if hasattr(self, '_fac_update_impacto_ui'):
            self._fac_update_impacto_ui()
    except Exception:
        pass
    try:
        if '_os_factura_context_update_ui' in globals():
            _os_factura_context_update_ui(self)
    except Exception:
        pass
    try:
        _rem_update_factura_context_ui(self)
    except Exception:
        pass


def _rem_facturacion_tab_esta_armada(self) -> bool:
    try:
        return bool(getattr(self, 'fac_tab_emit', None) is not None and getattr(self, 'fac_items_lf', None) is not None)
    except Exception:
        return False


def _rem_asegurar_facturacion_sin_reiniciar(self) -> None:
    snap = _rem_facturacion_preparacion_snapshot(self)
    try:
        if not _rem_facturacion_tab_esta_armada(self):
            crear = getattr(self, '_crear_tab_facturacion', None)
            if callable(crear):
                crear()
                _rem_facturacion_restaurar_snapshot(self, snap)
    except Exception:
        try:
            _rem_facturacion_restaurar_snapshot(self, snap)
        except Exception:
            pass
    try:
        if hasattr(self, 'notebook') and hasattr(self, 'fac_subnb'):
            self.notebook.select(self.fac_subnb.master)
            self.fac_subnb.select(self.fac_tab_emit)
    except Exception:
        pass


def _rem_ajustar_concepto_factura_al_sumar_remito(self, current_items: list, nuevos_items: list) -> None:
    try:
        if not hasattr(self, 'fac_concepto_var'):
            return
        actual = str(self.fac_concepto_var.get() or '').strip()
        hay_items_previos = bool(list(current_items or []))
        hay_servicio_previo = actual.casefold() in ('servicios', 'productos y servicios')
        if not hay_servicio_previo:
            for it in list(current_items or []):
                if not isinstance(it, dict):
                    continue
                desc = str(it.get('desc') or it.get('descripcion') or '').strip().casefold()
                if bool(it.get('stock_ya_impactado_por_orden_servicio')) and (
                    desc.startswith('servicio') or not str(it.get('codigo') or '').strip()
                ):
                    hay_servicio_previo = True
                    break
        if hay_items_previos and hay_servicio_previo and nuevos_items:
            self.fac_concepto_var.set('Productos y Servicios')
        elif not hay_items_previos:
            self.fac_concepto_var.set('Productos')
        elif not actual:
            self.fac_concepto_var.set('Productos')
        if hasattr(self, '_fac_on_concepto_changed'):
            self._fac_on_concepto_changed()
    except Exception:
        pass


def _rem_update_factura_context_ui(self):
    ctx = _rem_factura_context_get(self)
    remitos = _rem_factura_context_remitos(ctx)
    frame = getattr(self, 'fac_remito_ctx_frame', None)
    var = getattr(self, 'fac_remito_ctx_var', None)
    if var is not None:
        txt = ''
        if remitos:
            numeros = [str(r.get('numero') or r.get('remito_id') or '').strip() for r in remitos]
            numeros = [n for n in numeros if n]
            etiqueta = ', '.join(numeros[:4])
            if len(numeros) > 4:
                etiqueta += f" +{len(numeros) - 4}"
            txt = f"Origen remitos activos ({len(remitos)}): {etiqueta}"
            detalle = str(ctx.get('cliente', '') or ctx.get('detalle', '') or '').strip()
            if detalle:
                txt += f" | {detalle}"
            txt += ' | permite sumar remitos, órdenes e ítems manuales'
        try:
            var.set(txt)
        except Exception:
            pass
    if frame is None:
        return
    try:
        if remitos:
            if not frame.winfo_manager():
                pack_kwargs = dict(getattr(self, '_fac_remito_ctx_pack_kwargs', {}) or {})
                target = getattr(self, 'fac_items_lf', None)
                if target is not None:
                    pack_kwargs.setdefault('before', target)
                frame.pack(**pack_kwargs)
        else:
            if frame.winfo_manager():
                frame.pack_forget()
    except Exception:
        pass


def _rem_clear_factura_context(self):
    try:
        self._fac_origen_remito_ctx = {}
    except Exception:
        pass
    _rem_update_factura_context_ui(self)


def _rem_validate_factura_context_before_emit(self):
    ctx = _rem_factura_context_get(self)
    remitos_ctx = _rem_factura_context_remitos(ctx)
    if not remitos_ctx:
        return None

    rows: list[dict] = []
    for info in remitos_ctx:
        rid = int(info.get('remito_id') or 0)
        row = _rem_find_record_by_id(self, rid)
        if not isinstance(row, dict):
            numero = str(info.get('numero') or rid)
            raise ValueError(f'El remito vinculado {numero} ya no existe. Quitá el vínculo y cargalo nuevamente desde Historial de remitos.')
        estado = str(row.get('estado', '') or '').strip().upper()
        if estado == 'ANULADO':
            raise ValueError(f'El remito {str(row.get("numero", "") or rid)} está anulado y no se puede facturar.')
        if estado == 'ABIERTO':
            raise ValueError(f'Primero cerrá el remito {str(row.get("numero", "") or rid)} antes de pasarlo a Facturación.')
        if _rem_is_facturado_record(row):
            raise ValueError('Ese remito ya está facturado.\n\n' + (_rem_factura_link_summary(row) or 'Ya tiene una factura vinculada.'))
        rows.append(row)

    try:
        cli = self._fac_get_selected_cliente() if hasattr(self, '_fac_get_selected_cliente') else {}
    except Exception:
        cli = {}
    cli_name = str((cli or {}).get('nombre', '') or '').strip().casefold()
    cliente_ref = ''
    for row in rows:
        if str(row.get('cliente_origen', '') or '').strip() == 'manual':
            continue
        rem_name = str(row.get('cliente_nombre', '') or '').strip().casefold()
        if rem_name:
            if not cliente_ref:
                cliente_ref = rem_name
            elif rem_name != cliente_ref:
                raise ValueError('La factura tiene remitos de clientes distintos. Quitá el vínculo y preparala nuevamente.')
        if rem_name and cli_name and rem_name != cli_name:
            raise ValueError('El cliente seleccionado en Facturación ya no coincide con los remitos vinculados.\n\nQuitá el vínculo o volvé a traer los remitos desde Historial.')

    ids = [int(r.get('id') or 0) for r in rows if int(r.get('id') or 0) > 0]
    numeros = [str(r.get('numero', '') or '').strip() for r in rows if str(r.get('numero', '') or '').strip()]
    modos = [str(r.get('modo', '') or '').strip() for r in rows if str(r.get('modo', '') or '').strip()]
    return {
        'remitos': rows,
        'remito_ids': ids,
        'numeros': numeros,
        'modos': modos,
        'cliente': str(rows[0].get('cliente_nombre', '') or '') if rows else '',
        'remito_id': ids[0] if len(ids) == 1 else 0,
        'numero': ', '.join(numeros),
        'modo': modos[0] if len(set(modos)) == 1 and modos else '',
    }


def _rem_set_factura_context(self, row: dict | None):
    if not isinstance(row, dict):
        _rem_clear_factura_context(self)
        return
    ctx = _rem_factura_context_add_remito(_rem_factura_context_get(self), row)
    try:
        self._fac_origen_remito_ctx = ctx
    except Exception:
        pass
    _rem_update_factura_context_ui(self)


def _rem_selected_history_records(self) -> list[dict]:
    tree = getattr(self, 'rem_hist_tree', None)
    if tree is None:
        row = _rem_selected_history_record(self)
        return [row] if isinstance(row, dict) else []
    rows: list[dict] = []
    seen: set[int] = set()
    try:
        selected = list(tree.selection() or [])
    except Exception:
        selected = []
    if not selected:
        row = _rem_selected_history_record(self)
        return [row] if isinstance(row, dict) else []
    for iid_raw in selected:
        try:
            iid = str(iid_raw)
            rid = int(iid.split('_', 1)[1]) if '_' in iid else int(iid)
        except Exception:
            continue
        if rid in seen:
            continue
        seen.add(rid)
        row = _rem_find_live_row_ref(self, rid)
        if isinstance(row, dict):
            rows.append(row)
    return rows


def _rem_cliente_base_name(row: dict | None) -> str:
    return str((row or {}).get('cliente_nombre', '') or '').strip()


def _rem_cliente_nombre_normalizado(nombre: Any) -> str:
    """Devuelve un nombre comparable entre Remitos, Facturación y Órdenes.

    En Facturación/Órdenes el cliente puede venir como:
    ``Nombre | CUIT: ...``; en Remitos suele venir solamente ``Nombre``.
    Comparar los textos crudos hacía que una orden y un remito del mismo
    cliente se tomaran como clientes distintos.
    """
    txt = str(nombre or '').strip()
    if '| CUIT:' in txt:
        txt = txt.split('| CUIT:', 1)[0].strip()
    if ' | CUIT:' in txt:
        txt = txt.split(' | CUIT:', 1)[0].strip()
    return ' '.join(txt.split())


def _rem_cliente_nombre_cf(nombre: Any) -> str:
    return _rem_cliente_nombre_normalizado(nombre).casefold()


def _rem_cliente_de_contexto_ordenes(os_ctx: Any) -> str:
    if not isinstance(os_ctx, dict):
        return ''
    cliente = _rem_cliente_nombre_normalizado(os_ctx.get('cliente', ''))
    if cliente:
        return cliente
    raw = os_ctx.get('ordenes')
    if isinstance(raw, list):
        for row in raw:
            if isinstance(row, dict):
                cliente = _rem_cliente_nombre_normalizado(row.get('cliente', ''))
                if cliente:
                    return cliente
    return ''


def _rem_factura_selected_cliente_name(self) -> str:
    try:
        cli = self._fac_get_selected_cliente() if hasattr(self, '_fac_get_selected_cliente') else {}
        return str((cli or {}).get('nombre', '') or '').strip()
    except Exception:
        pass
    try:
        raw = str(getattr(self, 'fac_sel_var').get() or '').strip()
        return raw.split('| CUIT:', 1)[0].strip()
    except Exception:
        return ''


def _rem_find_combo_value_for_cliente(self, nombre_cli: str) -> str:
    nombre_cli = str(nombre_cli or '').strip()
    if not nombre_cli:
        return ''
    try:
        self._fac_refresh_combo()
    except Exception:
        pass
    try:
        valores = list(self.fac_combo.cget('values') or [])
    except Exception:
        valores = []
    if nombre_cli in valores:
        return nombre_cli
    for val in valores:
        base = str(val or '').split('| CUIT:', 1)[0].strip()
        if base.casefold() == nombre_cli.casefold():
            return str(val or '')
    for val in valores:
        base = str(val or '').split('| CUIT:', 1)[0].strip()
        if nombre_cli.casefold() in base.casefold() or base.casefold() in nombre_cli.casefold():
            return str(val or '')
    return nombre_cli


def _rem_cargar_en_facturacion(self):
    records = _rem_selected_history_records(self)
    if not records:
        messagebox.showwarning('Remitos', 'Seleccioná uno o más remitos para pasarlos a Facturación.')
        return

    reales: list[dict] = []
    seen: set[int] = set()
    for row in records:
        try:
            rid = int((row or {}).get('id') or 0)
        except Exception:
            rid = 0
        if rid <= 0 or rid in seen:
            continue
        real = _rem_find_record_by_id(self, rid) or row
        if not isinstance(real, dict):
            continue
        seen.add(rid)
        reales.append(real)

    if not reales:
        messagebox.showwarning('Remitos', 'No se pudo identificar el remito seleccionado.')
        return

    cliente_ref = _rem_cliente_base_name(reales[0])
    cliente_ref_cf = _rem_cliente_nombre_cf(cliente_ref)
    for row in reales:
        estado = str(row.get('estado', '') or '').strip().upper()
        if estado == 'ANULADO':
            messagebox.showwarning('Remitos', f"No se puede facturar un remito anulado.\n\nRemito: {str(row.get('numero', '') or '')}")
            return
        if estado == 'ABIERTO':
            messagebox.showwarning('Remitos', f"Primero cerrá el remito antes de pasarlo a Facturación.\n\nRemito: {str(row.get('numero', '') or '')}")
            return
        if _rem_is_facturado_record(row):
            messagebox.showwarning('Remitos', 'Ese remito ya está facturado.\n\n' + (_rem_factura_link_summary(row) or 'Ya tiene una factura vinculada.'))
            return
        if str(row.get('cliente_origen', '') or '').strip() != 'manual':
            cli = _rem_cliente_base_name(row)
            if cliente_ref_cf and cli and _rem_cliente_nombre_cf(cli) != cliente_ref_cf:
                messagebox.showwarning('Remitos', 'Para preparar una sola factura desde varios remitos, todos tienen que ser del mismo cliente.')
                return

    # No reconstruir Facturación si ya hay una factura en preparación.
    # Reconstruir la pestaña en este punto podía borrar ítems ya cargados desde
    # Órdenes de servicio, ítems manuales u otros remitos antes de sumar este remito.
    _rem_asegurar_facturacion_sin_reiniciar(self)

    ctx_actual = _rem_factura_context_get(self)
    remitos_actuales = _rem_factura_context_remitos(ctx_actual)
    ids_actuales = {int(r.get('remito_id') or 0) for r in remitos_actuales}

    # Validar que no se mezclen clientes distintos cuando ya había remitos u órdenes vinculadas.
    if remitos_actuales:
        cliente_ctx = str(ctx_actual.get('cliente', '') or ctx_actual.get('detalle', '') or '').strip()
        if cliente_ctx and cliente_ref and _rem_cliente_nombre_cf(cliente_ctx) != _rem_cliente_nombre_cf(cliente_ref):
            messagebox.showwarning('Remitos', 'La factura en preparación ya tiene remitos de otro cliente.\n\nUsá "Quitar vínculo" o emití/cancelá esa factura antes de cargar remitos de otro cliente.')
            return
    try:
        os_ctx = getattr(self, '_fac_origen_orden_servicio_ctx', None)
        os_cliente = _rem_cliente_de_contexto_ordenes(os_ctx)
        if os_cliente and cliente_ref and _rem_cliente_nombre_cf(os_cliente) != _rem_cliente_nombre_cf(cliente_ref):
            messagebox.showwarning('Remitos', 'La factura en preparación ya tiene órdenes de servicio de otro cliente.\n\nNo se puede sumar este remito a esa factura.')
            return
    except Exception:
        pass

    current_items = list(getattr(self, 'fac_items', []) or [])
    fac_cliente_actual = _rem_factura_selected_cliente_name(self)
    if current_items and fac_cliente_actual and cliente_ref and _rem_cliente_nombre_cf(fac_cliente_actual) not in ('consumidor final', _rem_cliente_nombre_cf(cliente_ref)):
        messagebox.showwarning('Remitos', 'La factura en preparación ya tiene ítems para otro cliente seleccionado.\n\nNo se cargó el remito para evitar mezclar clientes.')
        return

    nuevas = [row for row in reales if int(row.get('id') or 0) not in ids_actuales]
    if not nuevas:
        messagebox.showinfo('Remitos', 'El remito seleccionado ya estaba cargado en la factura en preparación.\n\nNo se duplicaron ítems.')
        return

    nuevos_items: list[dict] = []
    for row in nuevas:
        rem_id = int(row.get('id') or 0)
        rem_num = str(row.get('numero', '') or '').strip()
        for src in list(row.get('items') or []):
            if not isinstance(src, dict):
                continue
            iva_pct = _rem_safe_iva_pct(src.get('iva_pct', 0.0), 0.0)
            it = {
                'codigo': str(src.get('codigo', '') or '').strip(),
                'producto_id': int(src.get('producto_id') or 0) or None,
                'desc': str(src.get('descripcion', '') or '').strip(),
                'um': '07',
                'um_desc': 'UNIDAD',
                'qty': abs(safe_float(src.get('cantidad', 0.0))),
                'unit': safe_float(src.get('precio_unit', 0.0)),
                'iva_pct': iva_pct,
                'origen_remito_id': rem_id,
                'origen_remito_numero': rem_num,
                'stock_ya_impactado_por_remito': True,
            }
            if it.get('desc') and safe_float(it.get('qty', 0.0)) > 0:
                nuevos_items.append(it)
    if not nuevos_items:
        messagebox.showwarning('Remitos', 'El remito no tiene ítems válidos para cargar en Facturación.')
        return

    origen_manual = str(nuevas[0].get('cliente_origen', '') or '').strip() == 'manual'
    if not current_items:
        if origen_manual or not cliente_ref:
            try:
                self.fac_sel_var.set('CONSUMIDOR FINAL')
            except Exception:
                pass
        else:
            try:
                self.fac_sel_var.set(_rem_find_combo_value_for_cliente(self, cliente_ref) or 'CONSUMIDOR FINAL')
            except Exception:
                pass
        try:
            self._fac_load_hist()
        except Exception:
            pass
        try:
            self.fac_fecha_var.set(str(nuevas[0].get('fecha_ultima_entrega', '') or nuevas[0].get('fecha', '') or hoy_str()))
        except Exception:
            pass

    try:
        self.fac_items = current_items + nuevos_items
        self._fac_refresh_items()
    except Exception:
        self.fac_items = current_items + nuevos_items

    try:
        if any(abs(safe_float(it.get('iva_pct', 0.0)) - 21.0) < 1e-9 for it in nuevos_items):
            self.fac_iva_var.set('21')
        elif nuevos_items and not current_items:
            self.fac_iva_var.set(_rem_fmt_iva_pct(nuevos_items[0].get('iva_pct', 0.0)))
    except Exception:
        pass
    _rem_ajustar_concepto_factura_al_sumar_remito(self, current_items, nuevos_items)

    try:
        modos = [str(r.get('modo', '') or '').strip().upper() for r in nuevas]
        if any(m == 'CTACTE' for m in modos):
            self.fac_cond_venta_var.set('Cuenta Corriente')
            if hasattr(self, 'fac_impactar_ctacte_var'):
                self.fac_impactar_ctacte_var.set(False)
            if hasattr(self, 'fac_impactar_caja_var'):
                self.fac_impactar_caja_var.set(False)
        elif not current_items:
            self.fac_cond_venta_var.set('Contado')
        if hasattr(self, '_fac_update_impacto_ui'):
            self._fac_update_impacto_ui()
    except Exception:
        pass

    try:
        self.fac_desc_var.set('')
        self.fac_cod_var.set('')
        self.fac_qty_var.set('1')
        self.fac_unit_var.set('0')
        self.fac_item_iva_var.set('(General)')
    except Exception:
        pass

    ctx_nuevo = ctx_actual
    for row in nuevas:
        ctx_nuevo = _rem_factura_context_add_remito(ctx_nuevo, row)
        _rem_register_audit(self, 'REMITO_LLEVAR_A_FACTURACION', row=row, detalle=f"Remito enviado/sumado a Facturación {str(row.get('numero', '') or '')}")
    try:
        self._fac_origen_remito_ctx = ctx_nuevo
    except Exception:
        pass
    _rem_update_factura_context_ui(self)

    total_remitos = len(_rem_factura_context_remitos(ctx_nuevo))
    nums = ', '.join([str(r.get('numero', '') or '') for r in nuevas if str(r.get('numero', '') or '')][:6])
    msg = [
        'Remito(s) cargado(s) en Facturación.',
        '',
        f'Remitos sumados ahora: {len(nuevas)}' + (f' ({nums})' if nums else ''),
        f'Remitos vinculados en esta factura: {total_remitos}.',
        '',
        'Los ítems se agregan al final: no se borran ítems manuales, de otros remitos ni de órdenes de servicio.',
        'No se volverá a descontar stock por los ítems originados en remitos.',
    ]
    if any(str(r.get('modo', '') or '').strip().upper() == 'CTACTE' for r in nuevas):
        msg.append('Si el remito ya impactó cuenta corriente, la factura queda protegida para no duplicar ese cargo.')
    if origen_manual:
        msg.extend(['', 'Se cargó como CONSUMIDOR FINAL porque el remito es de cliente casual/manual. Revisalo antes de emitir.'])
    messagebox.showinfo('Remitos', '\n'.join(msg))


def _rem_hist_select_event_record(self, event=None):
    tree = getattr(self, 'rem_hist_tree', None)
    if tree is None or event is None:
        return None
    try:
        iid = tree.identify_row(event.y)
    except Exception:
        iid = ''
    if iid:
        try:
            tree.selection_set(iid)
            tree.focus(iid)
        except Exception:
            pass
    row = _rem_selected_history_record(self)
    _rem_refresh_entregas_tree(self)
    _rem_refresh_auditoria_tree(self)
    return row


def _rem_anular_seleccionado(self):
    row = _rem_selected_history_record(self)
    if not isinstance(row, dict):
        messagebox.showwarning('Remitos', 'Seleccioná un remito para anular.')
        return
    if str(row.get('estado', '') or '').strip().upper() == 'ANULADO':
        messagebox.showwarning('Remitos', 'El remito seleccionado ya está anulado.')
        return
    if _rem_is_facturado_record(row):
        messagebox.showwarning('Remitos', 'No podés anular un remito que ya está facturado.\n\n' + (_rem_factura_link_summary(row) or 'Primero tendrías que resolver la factura vinculada.'))
        return
    ok_lock, _lock_meta = _rem_acquire_row_lock(self, row, detail='ANULAR_REMITO')
    if not ok_lock:
        return
    if _background_prepare:
        # El proxy ya contiene copias aisladas de las colecciones comerciales.
        # Volver a duplicarlas para rollback consumía mucha CPU/RAM y mantenía
        # ocupado al intérprete mientras Tk intentaba responder. Si falla, se
        # descarta el proxy completo y no se publica ningún cambio.
        productos_snapshot = stock_snapshot = resumenes_snapshot = remitos_snapshot = None
    else:
        productos_snapshot = _snapshot_attr(self, 'productos')
        stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
        resumenes_snapshot = _snapshot_attr(self, 'resumenes')
        remitos_snapshot = _snapshot_attr(self, 'remitos')
    try:
        _rem_revert_record_effects(self, row)
        fecha_anulacion = hoy_str()
        now_iso = datetime.now().isoformat(timespec='seconds')
        row['estado'] = 'ANULADO'
        row['fecha_anulacion'] = fecha_anulacion
        row['updated_at'] = now_iso
        row['updated_by'] = _rem_current_user_name(self)
        row['updated_by_owner'] = _rem_owner_id(self)
        row['revision'] = int(row.get('revision', 0) or 0) + 1
        _rem_register_audit(self, 'REMITO_ANULAR', row=row, detalle=f"Remito anulado {str(row.get('numero', '') or '')}")
        pdf_path = _rem_choose_pdf_path(self, row, str(row.get('numero', '') or ''), str(row.get('cliente_nombre', '') or 'CLIENTE'), fecha_anulacion)
        row['pdf_path'] = pdf_path
        payloads = {'remitos': self.remitos, 'stock_movimientos': self.stock_movimientos, 'productos': self.productos}
        if str(row.get('modo', '') or '').strip().upper() == 'CTACTE':
            payloads['resumenes'] = self.resumenes
        _rem_persist_payloads(self, payloads)
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        pdf_ok = False
        try:
            _rem_generar_pdf(self, row, pdf_path)
            _rem_registrar_pdf_generado(self, row, pdf_path)
            pdf_ok = True
        except Exception as pdf_exc:
            try:
                log_exception('REMITOS', 'REMITO_ANULADO_PDF', pdf_exc)
            except Exception:
                pass
            messagebox.showwarning('Remitos', f'Remito anulado, pero falló la regeneración del PDF:\n{pdf_exc}')
        _rem_refrescar_lista_hist_clientes(self)
        _rem_hist_refrescar(self)
        _rem_refrescar_combo_abiertos(self)
        messagebox.showinfo('Remitos', f'Remito anulado correctamente.\n\nNúmero: {str(row.get("numero", "") or "")}')
        if pdf_ok:
            _rem_offer_open_pdf(pdf_path, title='Remitos', message='El PDF del remito anulado se generó correctamente.\n\n¿Querés abrirlo ahora?')
    except Exception as exc:
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        if _background_prepare:
            raise
        messagebox.showerror('Remitos', str(exc))
    finally:
        try:
            from gv_core_concurrency import release_lock
            release_lock(_rem_lock_name(int((row or {}).get('id') or 0)), _rem_owner_id(self))
        except Exception:
            pass


def _rem_eliminar_seleccionado(self):
    row = _rem_selected_history_record(self)
    if not isinstance(row, dict):
        messagebox.showwarning('Remitos', 'Seleccioná un remito para eliminar.')
        return
    if _rem_is_facturado_record(row):
        messagebox.showwarning('Remitos', 'No podés eliminar un remito que ya está facturado.\n\n' + (_rem_factura_link_summary(row) or 'Primero tendrías que resolver la factura vinculada.'))
        return
    numero = str(row.get('numero', '') or '')
    if not messagebox.askyesno('Remitos', f'¿Eliminar el remito {numero}?\n\nSe recalculará el stock y, si corresponde, la cuenta corriente.'):
        return
    ok_lock, _lock_meta = _rem_acquire_row_lock(self, row, detail='ELIMINAR_REMITO')
    if not ok_lock:
        return
    productos_snapshot = _snapshot_attr(self, 'productos')
    stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
    resumenes_snapshot = _snapshot_attr(self, 'resumenes')
    remitos_snapshot = _snapshot_attr(self, 'remitos')
    try:
        _rem_revert_record_effects(self, row)
        _rem_register_audit(self, 'REMITO_ELIMINAR', row=row, detalle=f"Remito eliminado {numero}")
        pdf_path = str(row.get('pdf_path', '') or '').strip()
        rem_root = _rem_ensure_root(self)
        rem_root['items'] = [it for it in list(rem_root.get('items') or []) if int(it.get('id') or 0) != int(row.get('id') or 0)]
        payloads = {'remitos': self.remitos, 'stock_movimientos': self.stock_movimientos, 'productos': self.productos}
        if str(row.get('modo', '') or '').strip().upper() == 'CTACTE':
            payloads['resumenes'] = self.resumenes
        _rem_persist_payloads(self, payloads)
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        pdf_warning = ''
        if pdf_path:
            try:
                _rem_delete_pdf_file(pdf_path)
            except Exception as pdf_exc:
                pdf_warning = f'\n\nNo se pudo eliminar el PDF asociado:\n{pdf_exc}'
        _rem_refrescar_lista_hist_clientes(self)
        _rem_hist_refrescar(self)
        _rem_refrescar_combo_abiertos(self)
        messagebox.showinfo('Remitos', f'Remito eliminado correctamente.\n\nNúmero: {numero}{pdf_warning}')
    except Exception as exc:
        if _background_prepare:
            # No se publicó ninguna colección del proxy al programa real; el caller
            # mostrará el error en el hilo principal. No usar messagebox desde worker.
            raise
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        messagebox.showerror('Remitos', str(exc))
    finally:
        try:
            from gv_core_concurrency import release_lock
            release_lock(_rem_lock_name(int((row or {}).get('id') or 0)), _rem_owner_id(self))
        except Exception:
            pass


def _rem_hist_popup(self, event=None):
    row = _rem_hist_select_event_record(self, event)
    tree = getattr(self, 'rem_hist_tree', None)
    if tree is None:
        return
    menu = tk.Menu(tree, tearoff=0)
    menu.add_command(label='Abrir PDF', command=lambda: _rem_open_pdf_hist(self))
    menu.add_command(label='Enviar...', command=lambda: _rem_enviar_pdf(self))
    menu.add_command(label='Mostrar en carpeta', command=lambda: _rem_mostrar_pdf_en_carpeta(self))
    menu.add_separator()
    menu.add_command(label='Modificar número', command=lambda: _rem_modificar_numero_seleccionado(self), state='normal' if isinstance(row, dict) and not _rem_is_facturado_record(row) else 'disabled')
    menu.add_separator()
    state_open = 'normal' if isinstance(row, dict) and _rem_is_open_record(row) else 'disabled'
    menu.add_command(label='Seguir cargando', command=lambda: _rem_cargar_seleccionado_para_seguir(self), state=state_open)
    menu.add_command(label='Cerrar remito', command=lambda: _rem_cerrar_seleccionado(self), state=state_open)
    menu.add_separator()
    state_fact = 'normal' if isinstance(row, dict) and (not _rem_is_open_record(row)) and str(row.get('estado', '') or '').strip().upper() != 'ANULADO' and (not _rem_is_facturado_record(row)) else 'disabled'
    menu.add_command(label='Traer a Facturación', command=lambda: _rem_cargar_en_facturacion(self), state=state_fact)
    menu.add_separator()
    menu.add_command(label='Anular remito', command=lambda: _rem_anular_seleccionado(self), state='normal' if isinstance(row, dict) else 'disabled')
    menu.add_command(label='Eliminar remito', command=lambda: _rem_eliminar_seleccionado(self), state='normal' if isinstance(row, dict) else 'disabled')
    menu.add_separator()
    menu.add_command(label='Refrescar', command=lambda: _rem_hist_refrescar(self))
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()
        except Exception:
            pass


def _rem_cerrar_seleccionado(self):
    row = _rem_selected_history_record(self)
    if not isinstance(row, dict):
        return
    if not _rem_is_open_record(row):
        messagebox.showwarning('Remitos', 'Seleccioná un remito abierto para cerrarlo.')
        return
    try:
        rem_id = int(row.get('id') or 0)
    except Exception:
        rem_id = 0
    ok_lock, _lock_meta = _rem_acquire_row_lock(self, row, detail='CERRAR_REMITO')
    if not ok_lock:
        return

    # IMPORTANTE:
    # _rem_acquire_row_lock() puede recargar self.remitos desde el repositorio para
    # validar bloqueos. En ese caso, la variable `row` que venía del historial puede
    # quedar apuntando a una referencia anterior. Si se modifica esa referencia vieja,
    # el PDF se genera cerrado pero el payload persistido conserva el remito ABIERTO.
    # Por eso, después del bloqueo se vuelve a enlazar el registro vivo de self.remitos
    # y, antes de guardar, se fuerza el commit del registro real dentro de la raíz.
    live_row = _rem_find_record_by_id(self, rem_id, refresh=False)
    if isinstance(live_row, dict):
        row = live_row
    if not isinstance(row, dict):
        messagebox.showwarning('Remitos', 'No se pudo encontrar el remito seleccionado para cerrarlo.')
        return
    if not _rem_is_open_record(row):
        _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
        _rem_refrescar_lista_hist_clientes(self, force=True)
        _rem_hist_refrescar(self, force=True)
        _rem_refrescar_combo_abiertos(self)
        messagebox.showinfo('Remitos', f'El remito ya figura cerrado.\n\nNúmero: {str(row.get("numero", "") or "")}')
        return

    productos_snapshot = _snapshot_attr(self, 'productos')
    stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
    resumenes_snapshot = _snapshot_attr(self, 'resumenes')
    remitos_snapshot = _snapshot_attr(self, 'remitos')
    try:
        fecha_cierre = hoy_str()
        now_iso = datetime.now().isoformat(timespec='seconds')
        row['estado'] = 'CERRADO'
        row['fecha_cierre'] = fecha_cierre
        row['updated_at'] = now_iso
        row['updated_by'] = _rem_current_user_name(self)
        row['updated_by_owner'] = _rem_owner_id(self)
        row['revision'] = int(row.get('revision', 0) or 0) + 1
        # El cierre libera el bloqueo persistente porque ya no queda en edición.
        row['edit_lock'] = {}
        _rem_register_audit(self, 'REMITO_CERRAR', row=row, detalle=f"Remito cerrado {str(row.get('numero', '') or '')}")
        pdf_path = _rem_choose_pdf_path(self, row, str(row.get('numero', '') or ''), str(row.get('cliente_nombre', '') or 'CLIENTE'), str(row.get('fecha_ultima_entrega', '') or row.get('fecha', '') or fecha_cierre))
        row['pdf_path'] = pdf_path
        row = _rem_commit_record_to_root(self, row) or row
        _rem_persist_payloads(self, {'remitos': self.remitos})
        _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
        pdf_ok = False
        try:
            _rem_generar_pdf(self, row, pdf_path)
            _rem_registrar_pdf_generado(self, row, pdf_path)
            pdf_ok = True
        except Exception as pdf_exc:
            try:
                log_exception('REMITOS', 'REMITO_CIERRE_PDF', pdf_exc)
            except Exception:
                pass
            messagebox.showwarning('Remitos', f'Remito cerrado, pero falló la regeneración del PDF:\n{pdf_exc}')
        # Reafirma el estado cerrado después del PDF por si alguna rutina intermedia
        # actualizó metadata del registro.
        try:
            row['estado'] = 'CERRADO'
            row['fecha_cierre'] = row.get('fecha_cierre') or fecha_cierre
            row['edit_lock'] = {}
            row = _rem_commit_record_to_root(self, row) or row
            _rem_persist_payloads(self, {'remitos': self.remitos})
            _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
        except Exception:
            pass
        _rem_refrescar_lista_hist_clientes(self, force=True)
        _rem_hist_refrescar(self, force=True)
        _rem_refrescar_combo_abiertos(self)
        messagebox.showinfo('Remitos', f'Remito cerrado correctamente.\n\nNúmero: {str(row.get("numero", "") or "")}')
        if pdf_ok:
            _rem_offer_open_pdf(pdf_path, title='Remitos', message='El PDF del remito cerrado se generó correctamente.\n\n¿Querés abrirlo ahora?')
    except Exception as exc:
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        messagebox.showerror('Remitos', str(exc))
    finally:
        try:
            if isinstance(row, dict):
                _rem_sync_persistent_lock(self, row, acquire=False, silent=True)
        except Exception:
            pass
        try:
            from gv_core_concurrency import release_lock
            release_lock(_rem_lock_name(int((row or {}).get('id') or 0)), _rem_owner_id(self))
        except Exception:
            pass

def _rem_cargar_seleccionado_para_seguir(self):
    row = _rem_selected_history_record(self)
    if isinstance(row, dict):
        row = _rem_find_record_by_id(self, int(row.get('id') or 0), refresh=True)
    if not isinstance(row, dict):
        return
    if not _rem_is_open_record(row):
        messagebox.showwarning('Remitos', 'Seleccioná un remito abierto para seguir cargándolo.')
        return
    try:
        self.rem_nb.select(0)
    except Exception:
        pass
    self.rem_items_actuales = []
    self.rem_codigo_var.set('')
    self.rem_desc_var.set('')
    self.rem_cant_var.set('1')
    self.rem_precio_var.set('')
    self.rem_fecha_var.set(hoy_str())
    _rem_refrescar_items_tree(self)
    _rem_refrescar_combo_abiertos(self)
    _rem_aplicar_record_a_formulario(self, row, dejar_abierto=True)


def _rem_install_after_profiler(self):
    """Instrumenta callbacks programados en el hilo Tk para encontrar el bloqueo real.

    No cambia la lógica comercial: mide callbacks individuales y registra los que
    tardan 150 ms o más, incluyendo el nombre y la línea de origen.
    """
    if getattr(self, '_rem_after_profiler_original', None) is not None:
        return
    try:
        original_after = self.after
        self._rem_after_profiler_original = original_after

        def _profiled_after(ms, func=None, *args):
            if not callable(func):
                return original_after(ms, func, *args)
            code = getattr(func, '__code__', None)
            nombre = getattr(func, '__qualname__', getattr(func, '__name__', type(func).__name__))
            origen = ''
            if code is not None:
                origen = f"{os.path.basename(code.co_filename)}:{code.co_firstlineno}"
            def _medido(*cb_args):
                inicio = time.perf_counter()
                try:
                    return func(*cb_args)
                finally:
                    duracion = time.perf_counter() - inicio
                    if duracion >= 0.15:
                        _rem_diag_timing('TK_CALLBACK_LENTO', duracion, f'nombre={nombre}; origen={origen}; after_ms={ms}')
            return original_after(ms, _medido, *args)

        self.after = _profiled_after
        _rem_diag_timing('TK_CALLBACK_PROFILER_INSTALADO', detalle='Se medirán callbacks Tk >= 0.150 s durante la emisión')
    except Exception as exc:
        try:
            _rem_diag_timing('ERROR_INSTALAR_TK_CALLBACK_PROFILER', detalle=f'{type(exc).__name__}: {exc}')
        except Exception:
            pass


def _rem_uninstall_after_profiler(self):
    try:
        original = getattr(self, '_rem_after_profiler_original', None)
        if original is not None:
            self.after = original
            self._rem_after_profiler_original = None
            _rem_diag_timing('TK_CALLBACK_PROFILER_RETIRADO')
    except Exception:
        pass


def _rem_progress_close(self):
    """Cierra la ventana de progreso del remito, siempre desde el hilo Tk."""
    try:
        after_id = getattr(self, '_rem_diag_heartbeat_id', None)
        if after_id:
            self.after_cancel(after_id)
        self._rem_diag_heartbeat_id = None
    except Exception:
        pass
    try:
        bar = getattr(self, '_rem_progress_bar', None)
        if bar is not None:
            bar.stop()
    except Exception:
        pass
    try:
        win = getattr(self, '_rem_progress_win', None)
        if win is not None and win.winfo_exists():
            win.destroy()
    except Exception:
        pass
    for attr in ('_rem_progress_win', '_rem_progress_content', '_rem_progress_bar', '_rem_progress_status_var', '_rem_progress_title_var', '_rem_progress_actions'):
        try:
            setattr(self, attr, None)
        except Exception:
            pass
    _rem_uninstall_after_profiler(self)


def _rem_diag_heartbeat(self):
    """Mide retrasos del bucle de eventos Tk mientras se muestra el progreso."""
    try:
        if not bool(getattr(self, '_rem_progress_win', None)):
            return
        now = time.perf_counter()
        prev = getattr(self, '_rem_diag_heartbeat_last', None)
        self._rem_diag_heartbeat_last = now
        if prev is not None:
            gap = now - prev
            if gap >= 0.65:
                _rem_diag_timing('BLOQUEO_BUCLE_TK', gap, 'La interfaz no pudo atender eventos durante ese intervalo')
        self._rem_diag_heartbeat_id = self.after(200, lambda: _rem_diag_heartbeat(self))
    except Exception:
        try:
            self._rem_diag_heartbeat_id = None
        except Exception:
            pass


def _rem_progress_open(self, numero: str = '', estado: str = 'Validando los datos del remito…'):
    """Abre y fuerza el dibujo de la ventana antes de iniciar el trabajo pesado."""
    if bool(getattr(self, '_rem_preflight_running', False)) or bool(getattr(self, '_rem_pdf_job_active', False)):
        return False
    _rem_progress_close(self)
    win = tk.Toplevel(self)
    win.title('VARITAMBO - Procesando remito')
    win.geometry('490x190')
    win.resizable(False, False)
    try:
        win.transient(self)
    except Exception:
        pass
    cont = ttk.Frame(win, padding=18)
    cont.pack(fill='both', expand=True)
    title_var = tk.StringVar(master=win, value=f'Procesando remito {numero}'.strip() if numero else 'Preparando remito…')
    status_var = tk.StringVar(master=win, value=estado)
    ttk.Label(cont, textvariable=title_var, font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(0, 8))
    ttk.Label(cont, textvariable=status_var, wraplength=440).pack(anchor='w', pady=(0, 10))
    bar = ttk.Progressbar(cont, mode='indeterminate', length=440)
    bar.pack(fill='x')
    bar.start(12)
    ttk.Label(cont, text='La operación continúa en curso. No vuelvas a presionar Guardar.', wraplength=440).pack(anchor='w', pady=(10, 0))
    win.protocol('WM_DELETE_WINDOW', win.withdraw)
    self._rem_progress_win = win
    self._rem_progress_content = cont
    self._rem_progress_bar = bar
    self._rem_progress_status_var = status_var
    self._rem_progress_title_var = title_var
    # Forzar que Windows dibuje la ventana antes de iniciar validaciones/guardado.
    win.update_idletasks()
    win.update()
    self._rem_diag_heartbeat_last = time.perf_counter()
    try:
        self._rem_diag_heartbeat_id = self.after(200, lambda: _rem_diag_heartbeat(self))
    except Exception:
        self._rem_diag_heartbeat_id = None
    _rem_diag_timing('PROGRESO_ABIERTO', detalle=f'numero={numero or "sin_asignar"}')
    return True


def _rem_progress_status(self, text: str, numero: str = ''):
    # El cálculo de preparación usa un proxy sin interfaz; nunca tocar Tk desde el worker.
    if bool(getattr(self, '_rem_background_prepare', False)):
        return
    try:
        var = getattr(self, '_rem_progress_status_var', None)
        if var is not None:
            var.set(str(text or 'Procesando…'))
        title = getattr(self, '_rem_progress_title_var', None)
        if title is not None and numero:
            title.set(f'Procesando remito {numero}')
        win = getattr(self, '_rem_progress_win', None)
        if win is not None and win.winfo_exists():
            win.update_idletasks()
    except Exception:
        pass


def _rem_pdf_en_segundo_plano(self, record: dict, pdf_path: str, old_pdf_path: str,
                              numero: str, cliente_nombre: str, items_count: int,
                              accion: str, saved_items_editados: bool, estado_final: str,
                              mensaje: str, modo: str, payloads_pendientes: dict | None = None):
    """Persiste los cambios del remito y genera el PDF fuera del hilo de Tk.

    La mutación comercial ya se preparó en memoria en el hilo principal. La escritura
    del backend y la generación del PDF son operaciones de E/S y se ejecutan aquí
    para que la interfaz no espere por PostgreSQL/disco. El worker nunca toca widgets."""
    if bool(getattr(self, '_rem_pdf_job_active', False)):
        messagebox.showwarning('Remitos', 'Ya hay un PDF de remito en proceso. Esperá a que termine.')
        return

    resultado = Queue()
    registro_pdf = copy.deepcopy(record or {})
    ruta_pdf = str(pdf_path or '')
    self._rem_pdf_job_active = True
    win = getattr(self, '_rem_progress_win', None)
    barra = getattr(self, '_rem_progress_bar', None)
    estado_var = getattr(self, '_rem_progress_status_var', None)
    try:
        if win is None or not win.winfo_exists():
            _rem_progress_open(self, numero, 'Guardando datos y generando el PDF…')
            win = getattr(self, '_rem_progress_win', None)
            barra = getattr(self, '_rem_progress_bar', None)
            estado_var = getattr(self, '_rem_progress_status_var', None)
        _rem_progress_status(self, 'Guardando los datos en el backend y generando el PDF…', numero)
    except Exception as exc:
        try:
            log_event('REMITOS', 'No se pudo mostrar ventana de progreso', detalle=f'{type(exc).__name__}: {exc}')
        except Exception:
            pass
        win = None
        barra = None
        estado_var = None

    def _worker():
        etapa = 'guardado'
        etapa_t0 = time.perf_counter()
        total_t0 = etapa_t0
        try:
            # La escritura de PostgreSQL/archivos puede tardar. Se hace fuera del
            # hilo de Tk. Se persiste una copia estable para no serializar widgets.
            if payloads_pendientes:
                from gv_data_backend import _ensure_backend_on_app, _normalize_collection_payload, _sync_legacy_exports
                backend = _ensure_backend_on_app(self)
                normalizados = {
                    str(nombre): _normalize_collection_payload(str(nombre), datos)
                    for nombre, datos in dict(payloads_pendientes).items()
                }
                backend.save_many(normalizados)
                _rem_diag_timing('BACKEND_SAVE_MANY', time.perf_counter() - etapa_t0, f'numero={numero}; colecciones={len(normalizados)}')
                etapa_t0 = time.perf_counter()
                try:
                    _sync_legacy_exports(self, normalizados, str(getattr(backend, 'mode', '') or '').strip().lower())
                except Exception:
                    # Los exports heredados son auxiliares; el backend principal ya
                    # confirmó el guardado y no deben impedir la generación del PDF.
                    pass
            etapa = 'pdf'
            etapa_t0 = time.perf_counter()
            # _rem_generar_pdf no usa self ni widgets: recibe únicamente una copia de datos.
            _rem_generar_pdf(None, registro_pdf, ruta_pdf)
            _rem_diag_timing('GENERAR_PDF', time.perf_counter() - etapa_t0, f'numero={numero}; items={items_count}')
            # Registrar metadatos del PDF implica revisar rutas, escribir un .meta.json
            # y actualizar el registro de archivos generados. No hacerlo en el callback
            # Tk de finalización: los diagnósticos detectaron que _poll tardaba >1 s.
            etapa_t0 = time.perf_counter()
            try:
                _rem_registrar_pdf_generado(self, registro_pdf, ruta_pdf)
            except Exception as exc:
                _rem_diag_timing('ERROR_REGISTRAR_PDF_GENERADO', detalle=f'{type(exc).__name__}: {exc}')
            _rem_diag_timing('REGISTRAR_PDF_GENERADO_WORKER', time.perf_counter() - etapa_t0, f'numero={numero}')
            _rem_diag_timing('WORKER_GUARDADO_PDF_TOTAL', time.perf_counter() - total_t0, f'numero={numero}')
            resultado.put({'ok': True, 'pdf_registrado': True})
        except Exception as exc:
            _rem_diag_timing('ERROR_WORKER_GUARDADO_PDF', time.perf_counter() - total_t0, f'numero={numero}; etapa={etapa}; error={type(exc).__name__}: {exc}')
            resultado.put({'ok': False, 'etapa': etapa, 'error': str(exc), 'traceback': traceback.format_exc()})

    def _finalizar(resultado_worker):
        # El PDF puede terminar antes que el recálculo de costos disparado por el
        # remito. No cerrar la ventana de progreso todavía: en los diagnósticos
        # anteriores desaparecía y quedaban varios segundos de trabajo pendiente.
        self._rem_pdf_job_active = False
        final_ui_t0 = time.perf_counter()

        pdf_ok = bool(resultado_worker.get('ok'))
        etapa_error = str(resultado_worker.get('etapa', '') or '')
        if pdf_ok:
            if old_pdf_path and old_pdf_path != ruta_pdf:
                try:
                    _rem_delete_pdf_file(old_pdf_path)
                except Exception:
                    pass
            try:
                log_event('REMITOS', 'Remito guardado', detalle=f'Numero={numero} | Cliente={cliente_nombre} | Items={items_count} | Modo={modo} | Accion={accion} | Estado={estado_final}')
            except Exception:
                pass
        else:
            error = str(resultado_worker.get('error', 'Error desconocido'))
            try:
                log_event('REMITOS', 'Error en proceso de guardado/PDF en segundo plano', detalle=f'Remito={numero} | Etapa={etapa_error} | {error}\n{resultado_worker.get("traceback", "")}')
            except Exception:
                pass
            if etapa_error == 'guardado':
                messagebox.showerror('Remitos', f'No se pudo confirmar el guardado del remito {numero} en el backend. La operación no se marcará como finalizada. Revisá el estado de la conexión antes de reintentar.\n\nError: {error}')
            else:
                messagebox.showwarning('Remitos', f'Remito guardado, pero falló la generación del PDF:\n{error}')
        t_refresh = time.perf_counter()
        try:
            _rem_refrescar_lista_hist_clientes(self)
            _rem_diag_timing('ACTUALIZAR_LISTA_HIST_CLIENTES', time.perf_counter() - t_refresh, f'numero={numero}')
            t_refresh = time.perf_counter()
            _rem_hist_refrescar(self)
            _rem_diag_timing('ACTUALIZAR_HISTORIAL_REMITOS', time.perf_counter() - t_refresh, f'numero={numero}')
        except Exception as exc:
            _rem_diag_timing('ERROR_ACTUALIZAR_PANTALLAS', detalle=f'numero={numero}; {type(exc).__name__}: {exc}')
            try:
                log_event('REMITOS', 'Aviso al actualizar historial después de guardar', detalle=f'{type(exc).__name__}: {exc}')
            except Exception:
                pass

        def _cerrar_y_notificar():
            _rem_diag_timing('FINALIZACION_UI_REMITO', time.perf_counter() - final_ui_t0, f'numero={numero}')
            # No usar messagebox.showinfo/askyesno en la finalización exitosa:
            # son ventanas modales y bloquean el bucle Tk hasta que el usuario
            # responda. En equipos donde quedan detrás de la ventana principal,
            # eso se percibe como otro congelamiento justo al terminar el remito.
            if pdf_ok:
                mensaje_final = f'{mensaje}\n\nNúmero: {numero}'
                if estado_final == 'ABIERTO':
                    mensaje_final += '\n\nEl remito quedó ABIERTO para seguir cargándolo después.'
                jobs_finales = getattr(self, '_rem_runtime_jobs', None)
                costos_siguen = (
                    bool(getattr(self, '_rem_cost_refresh_active', False))
                    or bool(getattr(self, '_rem_cost_refresh_pending', False))
                    or (isinstance(jobs_finales, dict) and bool(jobs_finales.get('rem_cost_refresh')))
                )
                if costos_siguen:
                    mensaje_final += '\n\nLa actualización de costos continúa en segundo plano.'
                _rem_progress_status(self, mensaje_final, numero)
                try:
                    win_fin = getattr(self, '_rem_progress_win', None)
                    bar_fin = getattr(self, '_rem_progress_bar', None)
                    if bar_fin is not None:
                        try:
                            bar_fin.stop()
                            bar_fin.configure(mode='determinate', maximum=100, value=100)
                        except Exception:
                            pass
                    content_fin = getattr(self, '_rem_progress_content', None)
                    if content_fin is not None and content_fin.winfo_exists():
                        acciones = ttk.Frame(content_fin)
                        acciones.pack(fill='x', pady=(12, 0))
                        self._rem_progress_actions = acciones
                        def _cerrar_fin():
                            _rem_progress_close(self)
                        def _abrir_pdf_fin():
                            _rem_progress_close(self)
                            try:
                                ruta_resuelta = resolver_ruta_archivo_generado(str(ruta_pdf or ''), kind='pdf', search=True)
                                if ruta_resuelta and os.path.exists(ruta_resuelta):
                                    abrir_pdf(ruta_resuelta)
                                else:
                                    messagebox.showwarning('Remitos', 'El remito se guardó, pero no se encontró el PDF para abrirlo.', parent=self)
                            except Exception as exc:
                                messagebox.showerror('Remitos', f'No se pudo abrir el PDF:\n{exc}', parent=self)
                        ttk.Button(acciones, text='Abrir PDF', command=_abrir_pdf_fin).pack(side='right', padx=(6, 0))
                        ttk.Button(acciones, text='Cerrar', command=_cerrar_fin).pack(side='right')
                        if win_fin is not None and win_fin.winfo_exists():
                            try:
                                win_fin.geometry('490x230')
                                win_fin.lift()
                            except Exception:
                                pass
                        return
                except Exception as exc:
                    _rem_diag_timing('ERROR_UI_FIN_REMITO', detalle=f'{type(exc).__name__}: {exc}')
                # Si no se pudo mostrar la confirmación no modal, cerrar de forma
                # segura sin abrir diálogos modales de éxito.
                _rem_progress_close(self)
                return
            _rem_progress_close(self)
            # Los errores sí requieren explicación; se muestran con padre explícito
            # para que el diálogo no quede oculto detrás de la ventana principal.
            if etapa_error == 'pdf':
                messagebox.showwarning('Remitos', f'Remito guardado, pero falló la generación del PDF.', parent=self)

        def _esperar_costos_y_finalizar(inicio_espera=None):
            # El remito y su PDF ya quedaron guardados. No mantener abierta la
            # ventana de progreso esperando un recálculo de costos independiente:
            # esa espera hacía que el usuario percibiera que la emisión seguía
            # trabada durante varios segundos adicionales.
            jobs_actuales = getattr(self, '_rem_runtime_jobs', None)
            hay_job_costos = isinstance(jobs_actuales, dict) and bool(jobs_actuales.get('rem_cost_refresh'))
            hay_costos_pendientes = (
                bool(getattr(self, '_rem_cost_refresh_active', False))
                or bool(getattr(self, '_rem_cost_refresh_pending', False))
                or hay_job_costos
            )
            if hay_costos_pendientes:
                _rem_diag_timing('COSTOS_CONTINUAN_TRAS_FINALIZAR_REMITO', 0.0, f'numero={numero}')
            _cerrar_y_notificar()

        _esperar_costos_y_finalizar()

    def _poll():
        try:
            item = resultado.get_nowait()
        except Empty:
            try:
                if win is not None and win.winfo_exists():
                    _rem_progress_status(self, 'Guardando los datos en el servidor y preparando el PDF…', numero)
            except Exception:
                pass
            try:
                self.after(100, _poll)
            except Exception:
                self._rem_pdf_job_active = False
            return
        try:
            _finalizar(item)
        except Exception as exc:
            self._rem_pdf_job_active = False
            _rem_progress_close(self)
            try:
                log_event('REMITOS', 'Error al finalizar tarea PDF', detalle=f'{type(exc).__name__}: {exc}')
            except Exception:
                pass
            try:
                messagebox.showerror('Remitos', f'El remito quedó guardado, pero hubo un problema al finalizar la tarea del PDF:\n{exc}')
            except Exception:
                pass

    threading.Thread(target=_worker, name='VARITAMBO-RemitoPDF', daemon=True).start()
    try:
        self.after(100, _poll)
    except Exception:
        self._rem_pdf_job_active = False


def _rem_guardar_y_pdf_impl(self, *, _preloaded: bool = False, _background_prepare: bool = False):
    if bool(getattr(self, '_rem_pdf_job_active', False)):
        msg = 'El PDF del remito anterior todavía se está generando. Esperá a que termine.'
        if _background_prepare:
            raise ValueError(msg)
        messagebox.showinfo('Remitos', msg)
        return
    fecha = str(self.rem_fecha_var.get() or '').strip() or hoy_str()
    if parse_fecha_ddmmyyyy(fecha) is None:
        msg = 'La fecha debe estar en formato DD/MM/AAAA.'
        if _background_prepare:
            raise ValueError(msg)
        messagebox.showwarning('Remitos', msg)
        return
    items_ui = list(getattr(self, 'rem_items_actuales', []) or [])
    if not items_ui:
        msg = 'Agregá al menos un ítem al remito.'
        if _background_prepare:
            raise ValueError(msg)
        messagebox.showwarning('Remitos', msg)
        return

    open_label = str(getattr(self, 'rem_abierto_sel_var', tk.StringVar()).get() or '').strip()
    open_id = int((getattr(self, '_rem_open_map', {}) or {}).get(open_label) or 0)
    open_record = _rem_find_record_by_id(self, open_id, refresh=(not _preloaded)) if open_id > 0 else None
    if isinstance(open_record, dict):
        _rem_validate_bound_row(self, open_record, require_lock=True, refresh=(not _preloaded))
        # _rem_validate_bound_row puede recargar self.remitos para validar la
        # versión actual. Re-vinculamos el registro a la raíz recién cargada
        # para que los cambios de cantidad/quitar línea se persistan en el
        # programa y no solo lleguen al PDF.
        fresh_open_record = _rem_find_record_by_id(self, int(open_record.get('id') or 0), refresh=False)
        if isinstance(fresh_open_record, dict):
            open_record = fresh_open_record

    if isinstance(open_record, dict):
        cliente = {
            'nombre': str(open_record.get('cliente_nombre', '') or ''),
            'cuit': str(open_record.get('cliente_cuit', '') or ''),
            'telefono': str(open_record.get('cliente_telefono', '') or ''),
            'direccion': str(open_record.get('cliente_direccion', '') or ''),
            'email': str(open_record.get('cliente_email', '') or ''),
        }
        cliente_key = str(open_record.get('cliente_key', '') or '').strip()
        origen_cliente = str(open_record.get('cliente_origen', '') or 'manual').strip() or 'manual'
        usar_precios = bool(self.rem_usa_precios_var.get()) or any(abs(safe_float(it.get('precio_unit', 0.0))) > 0.0000001 for it in items_ui)
        mostrar_precios_pdf = bool(self.rem_mostrar_precios_pdf_var.get())
        permitir_negativo = bool(self.rem_permitir_negativo_var.get())
        iva_pct_default = _rem_safe_iva_pct(self.rem_iva_var.get(), open_record.get('iva_pct_default', 0.0))
        modo_txt = str(self.rem_modo_var.get() or '').strip()
        if modo_txt:
            modo = 'CTACTE' if 'corriente' in modo_txt.lower() else 'ENTREGA'
        else:
            modo = str(open_record.get('modo', '') or 'ENTREGA').strip().upper() or 'ENTREGA'
    else:
        try:
            cliente, cliente_key, origen_cliente = _rem_validate_context(self)
        except Exception as exc:
            if _background_prepare:
                raise
            messagebox.showwarning('Remitos', str(exc))
            return
        usar_precios = bool(self.rem_usa_precios_var.get())
        mostrar_precios_pdf = bool(self.rem_mostrar_precios_pdf_var.get())
        permitir_negativo = bool(self.rem_permitir_negativo_var.get())
        iva_pct_default = _rem_safe_iva_pct(self.rem_iva_var.get(), 0.0)
        modo_txt = str(self.rem_modo_var.get() or 'Solo entrega').strip()
        modo = 'CTACTE' if 'corriente' in modo_txt.lower() else 'ENTREGA'

    if modo == 'CTACTE' and origen_cliente != 'cliente':
        msg = 'Para remito a cuenta corriente necesitás seleccionar un cliente existente de la lista.'
        if _background_prepare:
            raise ValueError(msg)
        messagebox.showwarning('Remitos', msg)
        return
    if modo == 'CTACTE' and not usar_precios:
        msg = 'Para impactar en cuenta corriente activá \"Trabajar con precios\".'
        if _background_prepare:
            raise ValueError(msg)
        messagebox.showwarning('Remitos', msg)
        return

    productos_snapshot = _snapshot_attr(self, 'productos')
    stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
    resumenes_snapshot = _snapshot_attr(self, 'resumenes')
    remitos_snapshot = _snapshot_attr(self, 'remitos')

    try:
        _productos_ensure_root(self)
        stock_root = _stock_ensure_root(self)
        rem_root = _rem_ensure_root(self)
        rem_meta = rem_root.setdefault('_meta', {})
        now_iso = datetime.now().isoformat(timespec='seconds')
        dejar_abierto = bool(self.rem_dejar_abierto_var.get())
        incluir_historial_pdf = bool(self.rem_pdf_historial_var.get())

        numero_manual = _rem_numero_normalizar(getattr(self, 'rem_numero_var', tk.StringVar(value='')).get())
        if isinstance(open_record, dict):
            record = open_record
            rem_id = int(record.get('id') or 0)
            rem_num = int(record.get('num') or 0)
            numero_anterior = str(record.get('numero', '') or '').strip()
            numero = numero_manual or numero_anterior or f'R-{rem_num:08d}'
            if not numero:
                raise ValueError('Ingresá un número de remito válido.')
            if _rem_numero_existe(rem_root, numero, exclude_id=rem_id):
                raise ValueError(f'Ya existe otro remito con el número {numero}.')
            _rem_numero_sync_next(rem_meta, numero)
        else:
            rem_id = int(rem_meta.get('next_id', 1) or 1)
            rem_num = int(rem_meta.get('next_num', 1) or 1)
            numero_auto = f'R-{rem_num:08d}'
            if numero_manual:
                numero = numero_manual
                if _rem_numero_existe(rem_root, numero, exclude_id=0):
                    raise ValueError(f'Ya existe otro remito con el número {numero}.')
                _rem_numero_sync_next(rem_meta, numero)
            else:
                numero = numero_auto
                while _rem_numero_existe(rem_root, numero, exclude_id=0):
                    rem_num += 1
                    numero = f'R-{rem_num:08d}'
            rem_meta['next_id'] = rem_id + 1
            rem_meta['next_num'] = max(int(rem_meta.get('next_num', 1) or 1), rem_num + 1)
            numero_anterior = ''
            record = None

        stock_ids = []
        afectados = []
        existing_items = []
        new_items = []
        saved_items_editados = _rem_saved_items_changed(open_record, items_ui) if isinstance(open_record, dict) else False
        if isinstance(open_record, dict):
            if saved_items_editados:
                afectados.extend(sorted(_rem_revert_stock_for_rebuild(self, open_record)))
                existing_items = []
                new_items = [_rem_strip_runtime_item_fields(src) for src in items_ui]
            else:
                for src in items_ui:
                    if bool(src.get('_saved', False)):
                        existing_items.append(_rem_strip_runtime_item_fields(src))
                    else:
                        new_items.append(_rem_strip_runtime_item_fields(src))
                if not existing_items:
                    existing_items = [_rem_strip_runtime_item_fields(src) for src in list(open_record.get('items') or [])]
        else:
            new_items = [_rem_strip_runtime_item_fields(src) for src in items_ui]

        stock_jobs = []
        if isinstance(open_record, dict) and not saved_items_editados:
            for src in items_ui:
                if not bool(src.get('_saved', False)):
                    continue
                qty = abs(safe_float(src.get('_pending_qty', 0.0)))
                if qty <= 0:
                    continue
                stock_jobs.append((_rem_strip_runtime_item_fields(src), qty))
        for src in new_items:
            qty = abs(safe_float(src.get('cantidad', 0.0)))
            if qty <= 0:
                continue
            stock_jobs.append((src, qty))

        _rem_progress_status(self, 'Calculando movimientos de stock y cuenta corriente…', numero)
        # Optimización importante: no recalcular el saldo de TODO el historial por
        # cada ítem del remito. Se construye el mapa una sola vez y se actualiza
        # incrementalmente a medida que se agregan las salidas.
        stock_map = _stock_build_map(self)
        for src, qty in stock_jobs:
            pid_src = int(src.get('producto_id') or 0)
            if pid_src <= 0 or bool(src.get('producto_no_registrado', False)):
                # Ítem manual/no registrado en Productos: queda en el remito/PDF/factura,
                # pero no genera movimiento de stock ni exige existencia en Productos.
                continue
            prod = _rem_find_producto_by_id(self, pid_src)
            if not prod:
                raise ValueError(f"No se encontró el producto para '{src.get('codigo','') or src.get('descripcion','')}'.")
            pid = int(prod.get('id') or 0)
            current = safe_float(stock_map.get(pid, 0.0))
            final = current - qty
            if (not permitir_negativo) and final < -0.0000001:
                raise ValueError(f"Stock insuficiente para {src.get('descripcion', '') or src.get('codigo', '')}. Stock actual: {fmt_money_es(current)}")
            meta_stock = stock_root.setdefault('_meta', {})
            mov_id = int(meta_stock.get('next_id', 1) or 1)
            meta_stock['next_id'] = mov_id + 1
            stock_root.setdefault('movs', []).append({
                'id': mov_id,
                'producto_id': pid,
                'tipo': 'SALIDA',
                'fecha': fecha,
                'cantidad': -qty,
                'ajuste_objetivo': None,
                'motivo': f'REMITO {numero}',
                'obs': str(self.rem_obs_var.get() or '').strip(),
                'stock_previo': current,
                'stock_final': final,
                'creado': now_iso,
                'actualizado': now_iso,
                'origen_tipo': 'REMITO',
                'origen_remito_id': rem_id,
                'origen_numero': numero,
            })
            stock_ids.append(mov_id)
            afectados.append(pid)
            stock_map[pid] = final
        if isinstance(open_record, dict):
            _rem_sync_numero_en_movimientos_stock(self, rem_id, numero_anterior, numero)
        productos_afectados = sorted({int(x) for x in afectados if int(x) > 0})
        if productos_afectados:
            _stock_recalcular_productos(self, productos_afectados)
        _rem_schedule_cost_refresh(self, reason='guardar_remito')

        entrega_event = _rem_build_entrega_event(
            self,
            record=record,
            numero=numero,
            fecha=fecha,
            now_iso=now_iso,
            stock_jobs=stock_jobs,
            origen='APERTURA' if not isinstance(open_record, dict) else ('AJUSTE' if saved_items_editados else 'AGREGADO'),
        )

        if isinstance(record, dict):
            all_items = _rem_merge_item_rows(existing_items, new_items)
        else:
            all_items = _rem_merge_item_rows([], new_items)
        qty_total, subtotal_neto_total, iva_total, total_val = _rem_calc_amounts(all_items)
        ctacte_item_ids = list((record or {}).get('ctacte_item_ids') or [])
        if modo == 'CTACTE':
            ctacte_item_ids = _rem_ctacte_sync(self, cliente_key, numero, fecha, rem_id, total_val, existing_ids=ctacte_item_ids)

        cliente_nombre = str((cliente or {}).get('nombre', '') or '').strip()
        if not cliente_nombre:
            cliente_nombre = str((cliente or {}).get('razon_social', '') or '').strip()

        old_pdf_path = ''
        if isinstance(record, dict):
            old_pdf_path = str(record.get('pdf_path', '') or '').strip()
        estado_final = 'ABIERTO' if dejar_abierto else 'CERRADO'
        pdf_row_ref = None if (isinstance(record, dict) and numero_anterior and numero_anterior != numero) else record
        pdf_path = _rem_choose_pdf_path(self, pdf_row_ref, numero, cliente_nombre, fecha)
        if isinstance(record, dict):
            record.update({
                'numero': numero,
                'fecha_apertura': str(record.get('fecha_apertura', '') or record.get('fecha', '') or fecha),
                'fecha_ultima_entrega': fecha,
                'fecha_cierre': fecha if estado_final == 'CERRADO' else '',
                'estado': estado_final,
                'modo': modo,
                'cliente_key': cliente_key,
                'cliente_origen': origen_cliente,
                'cliente_nombre': cliente_nombre,
                'cliente_cuit': str((cliente or {}).get('cuit', '') or '').strip(),
                'cliente_telefono': str((cliente or {}).get('telefono', '') or '').strip(),
                'cliente_direccion': str((cliente or {}).get('direccion', '') or '').strip(),
                'cliente_email': str((cliente or {}).get('email', '') or '').strip(),
                'observaciones': str(self.rem_obs_var.get() or '').strip(),
                'usar_precios': usar_precios,
                'mostrar_precios_pdf': mostrar_precios_pdf,
                'permitir_stock_negativo': permitir_negativo,
                'pdf_incluir_historial_entregas': incluir_historial_pdf,
                'iva_pct_default': iva_pct_default,
                'cantidad_total': qty_total,
                'subtotal_neto': subtotal_neto_total,
                'iva_total': iva_total,
                'total': total_val,
                'items': all_items,
                'pdf_path': pdf_path,
                'stock_mov_ids': list(record.get('stock_mov_ids') or []) + stock_ids,
                'ctacte_item_ids': ctacte_item_ids,
                'stock_revertido': False,
                'ctacte_revertido': False,
                'updated_at': now_iso,
                'updated_by': _rem_current_user_name(self),
                'updated_by_owner': _rem_owner_id(self),
                'revision': int(record.get('revision', 0) or 0) + 1,
                'edit_lock': copy.deepcopy((record or {}).get('edit_lock') or {}),
            })
            _rem_append_entrega_event(record, entrega_event)
            audit_accion = 'REMITO_AJUSTAR_ITEMS' if saved_items_editados else 'REMITO_ACTUALIZAR'
            audit_detalle = f"Items ajustados en remito abierto {numero}. Items={len(all_items)} | Estado={estado_final}" if saved_items_editados else f"Entrega agregada al remito {numero}. Items={len(all_items)} | Estado={estado_final}"
            _rem_register_audit(self, audit_accion, row=record, detalle=audit_detalle, extra={'modo': modo, 'items': len(all_items), 'total': total_val})
        else:
            record = {
                'id': rem_id,
                'num': rem_num,
                'numero': numero,
                'fecha': fecha,
                'fecha_apertura': fecha,
                'fecha_ultima_entrega': fecha,
                'fecha_cierre': fecha if estado_final == 'CERRADO' else '',
                'estado': estado_final,
                'modo': modo,
                'cliente_key': cliente_key,
                'cliente_origen': origen_cliente,
                'cliente_nombre': cliente_nombre,
                'cliente_cuit': str((cliente or {}).get('cuit', '') or '').strip(),
                'cliente_telefono': str((cliente or {}).get('telefono', '') or '').strip(),
                'cliente_direccion': str((cliente or {}).get('direccion', '') or '').strip(),
                'cliente_email': str((cliente or {}).get('email', '') or '').strip(),
                'observaciones': str(self.rem_obs_var.get() or '').strip(),
                'usar_precios': usar_precios,
                'mostrar_precios_pdf': mostrar_precios_pdf,
                'permitir_stock_negativo': permitir_negativo,
                'pdf_incluir_historial_entregas': incluir_historial_pdf,
                'iva_pct_default': iva_pct_default,
                'cantidad_total': qty_total,
                'subtotal_neto': subtotal_neto_total,
                'iva_total': iva_total,
                'total': total_val,
                'items': all_items,
                'pdf_path': pdf_path,
                'stock_mov_ids': stock_ids,
                'ctacte_item_ids': ctacte_item_ids,
                'stock_revertido': False,
                'ctacte_revertido': False,
                'created_at': now_iso,
                'updated_at': now_iso,
                'updated_by': _rem_current_user_name(self),
                'updated_by_owner': _rem_owner_id(self),
                'revision': 1,
                'edit_lock': {},
                'usuario': str((getattr(self, 'usuario_actual', {}) or {}).get('usuario', '') or ''),
                'usuario_apertura': _rem_current_user_name(self),
            }
            _rem_append_entrega_event(record, entrega_event)
            _rem_register_audit(self, 'REMITO_CREAR', row=record, detalle=f"Remito creado {numero}. Items={len(all_items)} | Estado={estado_final}", extra={'modo': modo, 'items': len(all_items), 'total': total_val})
            rem_root.setdefault('items', []).append(record)

        record = _rem_commit_record_to_root(self, record)
        payloads = {'remitos': self.remitos, 'stock_movimientos': self.stock_movimientos, 'productos': self.productos}
        if modo == 'CTACTE':
            payloads['resumenes'] = self.resumenes
        # Mantener la limpieza de campos temporales, pero sacar la escritura lenta
        # del backend del hilo principal. Se copia el payload para que el worker no
        # serialice objetos que cambien mientras el usuario navega por otras áreas.
        _rem_strip_runtime_caches_from_remitos_root(payloads.get('remitos'))
        _rem_strip_runtime_caches_from_remitos_root(getattr(self, 'remitos', None))
        payloads_async = copy.deepcopy(payloads)
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        accion = 'actualizado' if open_record else 'guardado'
        mensaje = 'Se modificó el remito abierto y se recalcularon sus efectos.' if (open_record and saved_items_editados) else ('Se agregó mercadería al remito existente.' if open_record else 'Remito guardado correctamente.')
        if _background_prepare:
            # El cálculo y las copias costosas terminan en el worker. El hilo Tk solo
            # aplica las colecciones resultantes y lanza la persistencia/PDF asíncronos.
            return {
                'prepared': True, 'productos': self.productos,
                'stock_movimientos': self.stock_movimientos, 'resumenes': self.resumenes,
                'remitos': self.remitos, 'payloads': payloads_async, 'record': record,
                'pdf_path': pdf_path, 'old_pdf_path': old_pdf_path, 'numero': numero,
                'cliente_nombre': cliente_nombre, 'items_count': len(all_items),
                'accion': accion, 'saved_items_editados': saved_items_editados,
                'estado_final': estado_final, 'mensaje': mensaje, 'modo': modo,
                'audit_calls': list(getattr(self, '_rem_worker_audit_calls', []) or []),
                'needs_cost_refresh': bool(getattr(self, '_rem_needs_cost_refresh', False)),
            }
        # Limpiar ahora para que el callback no borre datos que el usuario cargue después.
        _rem_limpiar_formulario(self)
        _rem_progress_status(self, 'Preparando guardado y generación del PDF…', numero)
        _rem_pdf_en_segundo_plano(
            self,
            record=record,
            pdf_path=pdf_path,
            old_pdf_path=old_pdf_path,
            numero=numero,
            cliente_nombre=cliente_nombre,
            items_count=len(all_items),
            accion=accion,
            saved_items_editados=saved_items_editados,
            estado_final=estado_final,
            mensaje=mensaje,
            modo=modo,
            payloads_pendientes=payloads_async,
        )
        return
    except Exception as exc:
        if _background_prepare:
            # El worker no debe mostrar messageboxes ni tocar Tk. La excepción
            # vuelve al orquestador, que informa el error desde el hilo principal.
            raise
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        messagebox.showerror('Remitos', str(exc))




class _RemitoSnapshotVar:
    """Variable mínima de solo lectura para ejecutar la preparación sin Tk."""
    def __init__(self, value):
        self.value = value
    def get(self):
        return self.value
    def set(self, value):
        self.value = value


def _rem_start_background_prepare(self):
    """Prepara el remito en un worker con una copia aislada del estado comercial."""
    result_q = Queue()
    # Leer todas las Tk variables ahora, en el hilo principal; el worker no las toca.
    var_values = {}
    for name, value in list(getattr(self, '__dict__', {}).items()):
        if name.endswith('_var') and callable(getattr(value, 'get', None)):
            try:
                var_values[name] = value.get()
            except Exception:
                pass
    # El contenido de la grilla no es una Tk variable; se captura también en Tk.
    try:
        items_ui = copy.deepcopy(list(getattr(self, 'rem_items_actuales', []) or []))
    except Exception:
        items_ui = list(getattr(self, 'rem_items_actuales', []) or [])

    def _worker_prepare():
        t_prepare = time.perf_counter()
        try:
            # Copiar las colecciones pesadas dentro del worker, no en Tk.
            # No clonar la instancia Tk con copy.copy(): sus referencias internas
            # (tk, master, widgets y callbacks) pueden formar ciclos y provocar
            # RecursionError. El worker usa un proxy de datos sin heredar de Tk.
            proxy = SimpleNamespace()
            memo = {id(self): proxy}
            # Solo se aíslan las colecciones que el guardado del remito puede
            # modificar. Antes se hacía deepcopy de TODOS los diccionarios/listas
            # de la aplicación (clientes, facturas, caja, cheques, auditorías,
            # caches, etc.), una copia enorme que consumía CPU y ralentizaba Tk.
            # Las demás colecciones se comparten en lectura: este flujo no debe
            # mutarlas.
            colecciones_mutables_remito = {
                'productos', 'stock_movimientos', 'resumenes', 'remitos', 'clientes'
            }
            for name, value in list(getattr(self, '__dict__', {}).items()):
                if name.endswith('_var') and name in var_values:
                    setattr(proxy, name, _RemitoSnapshotVar(var_values[name]))
                elif (name in colecciones_mutables_remito or name == '_rem_runtime_cache') and isinstance(value, (dict, list, set, tuple)):
                    try:
                        setattr(proxy, name, copy.deepcopy(value, memo))
                    except Exception:
                        raise RuntimeError(f'No se pudo aislar la colección {name} para preparar el remito.')
                else:
                    # No copiar colecciones ajenas al remito ni referencias a widgets.
                    setattr(proxy, name, value)
            proxy.rem_items_actuales = items_ui
            proxy._rem_background_prepare = True
            proxy._rem_pdf_job_active = False
            _rem_invalidate_runtime_caches(proxy, 'remitos', 'productos', 'ui')
            # Capturar la auditoría durante el cálculo y aplicarla al terminar en Tk.
            proxy._rem_worker_audit_calls = []
            def _capture_audit(*args, **kwargs):
                proxy._rem_worker_audit_calls.append((args, kwargs))
            proxy._pro11c_registrar_auditoria = _capture_audit
            proxy._res_get_obj = None
            proxy._rem_progress_win = None
            proxy._rem_progress_bar = None
            proxy._rem_progress_status_var = None
            proxy._rem_progress_title_var = None
            prepared = _rem_guardar_y_pdf_impl(proxy, _preloaded=True, _background_prepare=True)
            if not isinstance(prepared, dict) or not prepared.get('prepared'):
                raise RuntimeError('La preparación del remito no devolvió un resultado válido.')
            _rem_diag_timing('PREPARACION_REMITO_WORKER', time.perf_counter() - t_prepare, f'items={len(items_ui)}')
            result_q.put({'ok': True, 'prepared': prepared})
        except Exception as exc:
            _rem_diag_timing('ERROR_PREPARACION_REMITO', time.perf_counter() - t_prepare, f'{type(exc).__name__}: {exc}')
            result_q.put({'ok': False, 'error': f'{type(exc).__name__}: {exc}', 'traceback': traceback.format_exc()})

    def _poll_prepare():
        try:
            item = result_q.get_nowait()
        except Empty:
            _rem_progress_status(self, 'Calculando stock, cuenta corriente y preparando los datos…')
            try:
                self.after(100, _poll_prepare)
            except Exception:
                self._rem_preflight_running = False
                _rem_progress_close(self)
            return
        if not item.get('ok'):
            self._rem_preflight_running = False
            _rem_progress_close(self)
            try:
                log_event('REMITOS', 'Error en preparación de remito en segundo plano', detalle=f"{item.get('error','')}\n{item.get('traceback','')}")
            except Exception:
                pass
            messagebox.showerror('Remitos', 'No se pudo preparar el remito. No se confirmó el guardado.\n\n' + str(item.get('error', 'Error desconocido')))
            return
        t_publish = time.perf_counter()
        prepared = item['prepared']
        # Publicar solo referencias ya calculadas; las tareas de UI se reparten
        # entre callbacks para que Tk pueda procesar eventos entre cada etapa.
        self.productos = prepared['productos']
        self.stock_movimientos = prepared['stock_movimientos']
        self.resumenes = prepared['resumenes']
        self.remitos = prepared['remitos']
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        _rem_diag_timing('PUBLICAR_COLECCIONES_REMITO', time.perf_counter() - t_publish, f"numero={prepared.get('numero','')}")
        audit_calls = list(prepared.get('audit_calls', []) or [])
        audit_fn = getattr(self, '_pro11c_registrar_auditoria', None)

        def _iniciar_guardado():
            # El preflight se mantiene activo hasta que el formulario esté limpio
            # y el trabajo asíncrono de backend/PDF ya haya arrancado.
            if bool(prepared.get('needs_cost_refresh', False)):
                try:
                    self._rem_needs_cost_refresh = False
                    t_cost = time.perf_counter()
                    _rem_schedule_cost_refresh(self, reason='guardar_remito')
                    _rem_diag_timing('PROGRAMAR_RECALCULO_COSTOS', time.perf_counter() - t_cost)
                except Exception:
                    pass
            _rem_progress_status(self, 'Guardando datos y generando PDF…', prepared['numero'])
            self._rem_preflight_running = False
            _rem_pdf_en_segundo_plano(
                self, record=prepared['record'], pdf_path=prepared['pdf_path'],
                old_pdf_path=prepared['old_pdf_path'], numero=prepared['numero'],
                cliente_nombre=prepared['cliente_nombre'], items_count=prepared['items_count'],
                accion=prepared['accion'], saved_items_editados=prepared['saved_items_editados'],
                estado_final=prepared['estado_final'], mensaje=prepared['mensaje'],
                modo=prepared['modo'], payloads_pendientes=prepared['payloads'],
            )

        def _registrar_auditoria_siguiente(indice=0):
            if callable(audit_fn) and indice < len(audit_calls):
                args, kwargs = audit_calls[indice]
                # La auditoría puede persistir en PostgreSQL y tardar cientos de ms.
                # Ejecutarla directamente en Tk provocaba un callback lento (~0,34 s).
                # Se usa el método original con un proxy sin widgets: la persistencia
                # queda en el worker y la colección resultante se publica en Tk.
                resultado_auditoria = Queue(maxsize=1)
                def _worker_auditoria():
                    t_audit = time.perf_counter()
                    try:
                        metodo = getattr(audit_fn, '__func__', None)
                        if metodo is None:
                            raise RuntimeError('No se pudo separar la persistencia de auditoría del hilo Tk')
                        class _ProxyAuditoria:
                            pass
                        proxy = _ProxyAuditoria()
                        proxy.auditoria_usuarios = copy.deepcopy(getattr(self, 'auditoria_usuarios', None))
                        proxy.usuario_actual = copy.deepcopy(getattr(self, 'usuario_actual', None))
                        proxy._pro11c_win = None  # evita cualquier consulta/actualización de widgets desde el worker
                        guardar = getattr(self, '_repo_save_auditoria_usuarios', None)
                        if callable(guardar):
                            proxy._pro11c_guardar_auditoria = lambda payload=None: guardar(payload)
                        else:
                            raise RuntimeError('No está disponible el guardado de auditoría')
                        metodo(proxy, *args, **kwargs)
                        resultado_auditoria.put({
                            'ok': True,
                            'payload': getattr(proxy, 'auditoria_usuarios', None),
                            'duracion': time.perf_counter() - t_audit,
                        })
                    except Exception as exc:
                        resultado_auditoria.put({'ok': False, 'error': f'{type(exc).__name__}: {exc}', 'duracion': time.perf_counter() - t_audit})
                threading.Thread(target=_worker_auditoria, name='VARITAMBO-RemitoAuditoria', daemon=True).start()
                def _poll_auditoria():
                    try:
                        resultado = resultado_auditoria.get_nowait()
                    except Empty:
                        try:
                            self.after(25, _poll_auditoria)
                        except Exception:
                            pass
                        return
                    if resultado.get('ok'):
                        self.auditoria_usuarios = resultado.get('payload')
                    _rem_diag_timing('REGISTRAR_AUDITORIA_REMITO_WORKER', resultado.get('duracion', 0.0), f"item={indice + 1}/{len(audit_calls)}; ok={resultado.get('ok')}")
                    if not resultado.get('ok'):
                        _rem_diag_timing('ERROR_AUDITORIA_REMITO_WORKER', detalle=resultado.get('error', 'Error desconocido'))
                    try:
                        self.after(1, lambda: _registrar_auditoria_siguiente(indice + 1))
                    except Exception:
                        _registrar_auditoria_siguiente(indice + 1)
                _poll_auditoria()
                return
            _rem_limpiar_formulario_por_etapas(self, al_terminar=_iniciar_guardado)

        _rem_diag_timing('PUBLICAR_RESULTADO_BASE', time.perf_counter() - t_publish, f"numero={prepared.get('numero','')}")
        try:
            self.after(1, _registrar_auditoria_siguiente)
        except Exception:
            _registrar_auditoria_siguiente()

    threading.Thread(target=_worker_prepare, name='VARITAMBO-RemitoPrepare', daemon=True).start()
    try:
        self.after(100, _poll_prepare)
    except Exception:
        self._rem_preflight_running = False
        _rem_progress_close(self)


def _rem_guardar_y_pdf(self):
    """Orquesta la emisión del remito sin ejecutar su preparación pesada en Tk.

    La recarga y la preparación comercial trabajan en workers separados. El worker
    de preparación usa un proxy con variables de solo lectura y colecciones aisladas;
    solo el hilo principal actualiza widgets, muestra mensajes y publica el resultado.
    La persistencia del backend y la generación del PDF usan su worker propio.
    """
    if bool(getattr(self, '_rem_pdf_job_active', False)) or bool(getattr(self, '_rem_preflight_running', False)):
        messagebox.showinfo('Remitos', 'Ya hay una operación de remito en curso. Esperá a que termine.')
        return
    if not _rem_progress_open(self, estado='Conectando y actualizando datos del servidor…'):
        messagebox.showerror('Remitos', 'No se pudo abrir la ventana de progreso. Revisá el registro de errores.')
        return
    _rem_install_after_profiler(self)
    self._rem_preflight_running = True
    resultado = Queue()

    def _worker_refresh():
        t0 = time.perf_counter()
        try:
            # Esta operación puede esperar a PostgreSQL/red. Nunca se ejecuta en Tk.
            _rem_reload_root_from_repo(self)
            _rem_diag_timing('RECARGA_BACKEND_ANTES_REMITO', time.perf_counter() - t0)
            resultado.put({'ok': True})
        except Exception as exc:
            _rem_diag_timing('ERROR_RECARGA_BACKEND', time.perf_counter() - t0, f'{type(exc).__name__}: {exc}')
            resultado.put({'ok': False, 'error': f'{type(exc).__name__}: {exc}', 'traceback': traceback.format_exc()})

    def _continuar():
        try:
            item = resultado.get_nowait()
        except Empty:
            _rem_progress_status(self, 'Esperando respuesta del servidor…')
            try:
                self.after(100, _continuar)
            except Exception:
                self._rem_preflight_running = False
                _rem_progress_close(self)
            return
        if not item.get('ok'):
            self._rem_preflight_running = False
            _rem_progress_close(self)
            try:
                log_event('REMITOS', 'Error al actualizar datos antes de guardar', detalle=f"{item.get('error','')}\n{item.get('traceback','')}")
            except Exception:
                pass
            messagebox.showerror('Remitos', 'No se pudieron actualizar los datos del servidor antes de guardar el remito.\n\n' + str(item.get('error', 'Error desconocido')))
            return
        _rem_progress_status(self, 'Datos actualizados. Calculando stock y preparando el remito en segundo plano…')
        _rem_start_background_prepare(self)

    threading.Thread(target=_worker_refresh, name='VARITAMBO-RemitoPreflight', daemon=True).start()
    try:
        self.after(100, _continuar)
    except Exception:
        self._rem_preflight_running = False
        _rem_progress_close(self)


def _rem_selected_history_record(self):
    tree = getattr(self, 'rem_hist_tree', None)
    if tree is None:
        return None
    try:
        sel = tree.selection()
        if not sel:
            self._rem_selected_hist_id = 0
            return None
        iid = str(sel[0])
        rid = int(iid.split('_', 1)[1]) if '_' in iid else int(iid)
    except Exception:
        self._rem_selected_hist_id = 0
        return None
    try:
        self._rem_selected_hist_id = rid
    except Exception:
        pass
    return _rem_find_live_row_ref(self, rid)


def _rem_open_pdf_hist(self, _event=None):
    row = _rem_selected_history_record(self)
    if not row:
        return
    path = str(row.get('pdf_path', '') or '').strip()
    if not path or not os.path.exists(path):
        messagebox.showwarning('Remitos', 'No se encontró el PDF del remito seleccionado.')
        return
    try:
        abrir_pdf(path)
    except Exception as exc:
        messagebox.showerror('Remitos', f'No se pudo abrir el PDF:\n{exc}')


def _rem_enviar_pdf(self):
    row = _rem_selected_history_record(self)
    if not row:
        return
    path = str(row.get('pdf_path', '') or '').strip()
    if not path or not os.path.exists(path):
        messagebox.showwarning('Remitos', 'No se encontró el PDF del remito seleccionado.')
        return
    try:
        try:
            from gv_core_whatsapp_envio import categoria_remito, pendiente_remito
            categoria = categoria_remito(row)
            pend = pendiente_remito(self, row)
        except Exception:
            categoria, pend = 'remito', None
        self._send_dialog_pdf(
            pdf_path=path,
            default_email=str(row.get('cliente_email', '') or ''),
            default_phone=str(row.get('cliente_telefono', '') or ''),
            title='Enviar remito',
            categoria=categoria,
            pendiente=pend,
        )
    except Exception as exc:
        messagebox.showerror('Remitos', f'No se pudo abrir el diálogo de envío:\n{exc}')


def _rem_mostrar_pdf_en_carpeta(self):
    row = _rem_selected_history_record(self)
    if not row:
        return
    path = str(row.get('pdf_path', '') or '').strip()
    if not path or not os.path.exists(path):
        messagebox.showwarning('Remitos', 'No se encontró el PDF del remito seleccionado.')
        return
    try:
        self._open_explorer_select(path)
    except Exception:
        pass



def _rem_sync_numero_en_ctacte(self, row: dict | None, numero_nuevo: str):
    if not isinstance(row, dict):
        return False
    cliente_key = str(row.get('cliente_key', '') or '').strip()
    ids = set()
    for x in list(row.get('ctacte_item_ids') or []):
        try:
            xid = int(x or 0)
        except Exception:
            xid = 0
        if xid > 0:
            ids.add(xid)
    if not cliente_key or not ids:
        return False
    try:
        obj = _rem_ctacte_obj(self, cliente_key)
        changed = False
        for it in list(obj.get('items') or []):
            try:
                iid = int(it.get('id') or 0)
            except Exception:
                iid = 0
            if iid in ids:
                it['orden'] = numero_nuevo
                it['factura'] = 'REMITO'
                it['origen_tipo'] = 'REMITO'
                it['origen_remito_id'] = int(row.get('id') or 0)
                changed = True
        return changed
    except Exception:
        return False


def _rem_modificar_numero_seleccionado(self):
    row = _rem_selected_history_record(self)
    if not isinstance(row, dict):
        messagebox.showwarning('Remitos', 'Seleccioná un remito para modificar el número.')
        return
    if _rem_is_facturado_record(row):
        messagebox.showwarning('Remitos', 'No podés modificar el número de un remito ya facturado. Primero resolvé la factura vinculada.')
        return
    actual = str(row.get('numero', '') or '').strip()
    nuevo = simpledialog.askstring('Modificar número de remito', 'Nuevo número de remito:', initialvalue=actual, parent=self)
    if nuevo is None:
        return
    nuevo = _rem_numero_normalizar(nuevo)
    if not nuevo:
        messagebox.showwarning('Remitos', 'Ingresá un número de remito válido.')
        return
    if nuevo == actual:
        return
    rem_root = _rem_ensure_root(self)
    rem_id = int(row.get('id') or 0)
    if _rem_numero_existe(rem_root, nuevo, exclude_id=rem_id):
        messagebox.showwarning('Remitos', f'Ya existe otro remito con el número {nuevo}.')
        return
    ok_lock, _lock_meta = _rem_acquire_row_lock(self, row, detail='MODIFICAR_NUMERO_REMITO')
    if not ok_lock:
        return
    productos_snapshot = _snapshot_attr(self, 'productos')
    stock_snapshot = _snapshot_attr(self, 'stock_movimientos')
    resumenes_snapshot = _snapshot_attr(self, 'resumenes')
    remitos_snapshot = _snapshot_attr(self, 'remitos')
    old_pdf_path = str(row.get('pdf_path', '') or '').strip()
    resumenes_changed = False
    try:
        now_iso = datetime.now().isoformat(timespec='seconds')
        row['numero'] = nuevo
        row['updated_at'] = now_iso
        row['updated_by'] = _rem_current_user_name(self)
        row['updated_by_owner'] = _rem_owner_id(self)
        row['revision'] = int(row.get('revision', 0) or 0) + 1
        _rem_numero_sync_next(rem_root.setdefault('_meta', {}), nuevo)
        _rem_sync_numero_en_movimientos_stock(self, rem_id, actual, nuevo)
        resumenes_changed = _rem_sync_numero_en_ctacte(self, row, nuevo)
        fecha_pdf = str(row.get('fecha_ultima_entrega', '') or row.get('fecha', '') or hoy_str())
        pdf_path = _rem_unique_pdf_path(_rem_build_pdf_folder(self, row), nuevo, str(row.get('cliente_nombre', '') or 'CLIENTE'))
        row['pdf_path'] = pdf_path
        _rem_register_audit(self, 'REMITO_MODIFICAR_NUMERO', row=row, detalle=f'Número modificado de {actual} a {nuevo}', extra={'anterior': actual, 'nuevo': nuevo})
        row = _rem_commit_record_to_root(self, row) or row
        payloads = {'remitos': self.remitos, 'stock_movimientos': self.stock_movimientos, 'productos': self.productos}
        if resumenes_changed:
            payloads['resumenes'] = self.resumenes
        _rem_persist_payloads(self, payloads)
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        pdf_ok = False
        try:
            _rem_generar_pdf(self, row, pdf_path)
            _rem_registrar_pdf_generado(self, row, pdf_path)
            pdf_ok = True
        except Exception as pdf_exc:
            try:
                log_exception('REMITOS', 'REMITO_MODIFICAR_NUMERO_PDF', pdf_exc)
            except Exception:
                pass
            messagebox.showwarning('Remitos', f'Número modificado, pero falló la regeneración del PDF:\n{pdf_exc}')
        if pdf_ok:
            try:
                row = _rem_commit_record_to_root(self, row) or row
                _rem_persist_payloads(self, {'remitos': self.remitos})
                _rem_invalidate_runtime_caches(self, 'remitos', 'ui')
            except Exception:
                pass
        if pdf_ok and old_pdf_path and old_pdf_path != pdf_path:
            try:
                _rem_delete_pdf_file(old_pdf_path)
            except Exception:
                pass
        _rem_refrescar_lista_hist_clientes(self, force=True)
        _rem_hist_refrescar(self, force=True)
        _rem_refrescar_combo_abiertos(self)
        messagebox.showinfo('Remitos', f'Número de remito modificado correctamente.\n\nAnterior: {actual}\nNuevo: {nuevo}')
    except Exception as exc:
        self.productos = productos_snapshot
        self.stock_movimientos = stock_snapshot
        self.resumenes = resumenes_snapshot
        self.remitos = remitos_snapshot
        _rem_invalidate_runtime_caches(self, 'remitos', 'productos', 'ui')
        messagebox.showerror('Remitos', f'No se pudo modificar el número de remito.\n\n{exc}')
    finally:
        try:
            from gv_core_concurrency import release_lock
            release_lock(_rem_lock_name(rem_id), _rem_owner_id(self))
        except Exception:
            pass



def _rem_refrescar_lista_hist_clientes(self, force: bool = False):
    lb = getattr(self, 'rem_hist_cli_list', None)
    if lb is None:
        return
    if not force and not _rem_history_tab_active(self):
        _rem_mark_dirty(self, 'hist_clientes')
        return
    current = ''
    try:
        sel = lb.curselection()
        if sel:
            current = lb.get(sel[0])
    except Exception:
        current = ''
    texto = str(getattr(self, 'rem_hist_buscar_var', tk.StringVar()).get() or '').strip().casefold()
    index = _rem_remitos_index_get(self)
    client_map = dict((index.get('hist_client_map') or {}))
    base_labels = list(index.get('hist_labels_sorted') or client_map.keys())
    labels = [label for label in base_labels if (not texto) or (texto in label.casefold())]
    sig = (texto, index.get('sig'))
    self._rem_hist_client_map = {label: client_map[label] for label in labels}
    if getattr(self, '_rem_hist_clients_sig', None) == sig:
        return
    try:
        self._rem_hist_clients_sig = sig
    except Exception:
        pass
    try:
        current_items = [str(lb.get(i) or '') for i in range(lb.size())]
    except Exception:
        current_items = []
    if current_items != labels:
        _rem_listbox_apply_values_async(self, lb, labels, job_name='rem_hist_clients_render')
    if current:
        def _restore_selection():
            try:
                idx = labels.index(current)
                lb.selection_clear(0, 'end')
                lb.selection_set(idx)
                lb.see(idx)
            except Exception:
                pass
        _rem_schedule_ui_job(self, 'rem_hist_clients_restore', _restore_selection, 90)




def _rem_hist_repintar_colores(self, tree, index: dict):
    """V_FIX_COLOR_PAGADOS / V_FIX_UI_PROFESIONAL: pinta cada fila visible del
    historial de remitos en verde (pagado) o amarillo (pago parcial), cruzando
    el remito con su movimiento en cuenta corriente, y le suma un rayado
    zebra sutil a las filas sin ese color (el color de pago siempre gana:
    el tag de zebra va primero, el de pago va último en la tupla). Solo
    lectura, no modifica nada del remito."""
    try:
        children = tree.get_children('')
    except Exception:
        return
    if not children:
        return
    by_id = (index or {}).get('by_id') or {}
    try:
        idx_by_id, _idx_fact = _gv_ctacte_item_index(self)
    except Exception:
        idx_by_id = {}
    for pos, iid in enumerate(children):
        rid = 0
        try:
            rid = int(str(iid).split('_', 1)[1])
        except Exception:
            rid = 0
        row = by_id.get(rid) if rid else None
        item_ids = list((row or {}).get('ctacte_item_ids') or [])
        tag = _gv_tag_por_ids(idx_by_id, item_ids)
        tags = []
        if pos % 2 == 1:
            tags.append('gv_zebra')
        if tag:
            tags.append(tag)
        try:
            tree.item(iid, tags=tuple(tags))
        except Exception:
            pass


def _rem_hist_refrescar(self, *_args, force: bool = False, **_kwargs):
    tree = getattr(self, 'rem_hist_tree', None)
    if tree is None:
        return
    if not force and not _rem_history_tab_active(self):
        _rem_mark_dirty(self, 'hist_tree', 'entregas', 'auditoria', 'lock_status')
        return
    selected_client = getattr(self, 'rem_hist_sel_token', None)
    index = _rem_remitos_index_get(self)
    if selected_client:
        rows = list((index.get('hist_tree_rows_by_token') or {}).get(selected_client, []))
        version = (selected_client, (index.get('hist_version_by_token') or {}).get(selected_client, ()))
    else:
        rows = list(index.get('hist_tree_rows_all') or [])
        version = (selected_client, index.get('hist_version_all'))
    if getattr(self, '_rem_hist_tree_sig', None) != version:
        try:
            self._rem_hist_tree_sig = version
        except Exception:
            pass
        _rem_tree_apply_rows_async(self, tree, rows, job_name='rem_hist_tree_render')
    # V_FIX_COLOR_PAGADOS: se repinta el color de las filas visibles cada vez
    # que se refresca esta pantalla (no solo cuando cambian los remitos en
    # sí), porque un pago puede registrarse desde Cuenta Corriente sin que el
    # remito haya cambiado. Es una pasada liviana sobre lo que ya está en
    # pantalla, no reconstruye toda la lista.
    try:
        _rem_hist_repintar_colores(self, tree, index)
    except Exception:
        pass
    # V_FIX_UI_PROFESIONAL: barra de totales al pie (cantidad + suma de $).
    try:
        by_id_map = index.get('by_id') or {}
        cant = len(rows)
        suma = 0.0
        for _iid, _vals in rows:
            try:
                rid2 = int(str(_iid).split('_', 1)[1])
            except Exception:
                rid2 = 0
            rowdata = by_id_map.get(rid2) if rid2 else None
            if rowdata:
                suma += safe_float(rowdata.get('total', 0.0))
        var = getattr(self, 'rem_hist_totales_var', None)
        if var is not None:
            var.set(f"{cant} remito(s)  —  Total: $ {fmt_money_es(suma)}")
    except Exception:
        pass
    _rem_mark_dirty(self, 'entregas', 'auditoria', 'lock_status')
    _rem_schedule_ui_job(self, 'hist_detalle_refresh', lambda: _rem_flush_dirty_views(self), 40)



def _rem_hist_on_select_cliente(self, _event=None):
    lb = getattr(self, 'rem_hist_cli_list', None)
    if lb is None:
        return
    try:
        sel = lb.curselection()
        if not sel:
            self.rem_hist_sel_token = None
        else:
            label = lb.get(sel[0])
            self.rem_hist_sel_token = (getattr(self, '_rem_hist_client_map', {}) or {}).get(label)
    except Exception:
        self.rem_hist_sel_token = None
    _rem_mark_dirty(self, 'hist_tree', 'entregas', 'auditoria', 'lock_status')
    _rem_schedule_ui_job(self, 'hist_client_select', lambda: _rem_flush_dirty_views(self), 40)


def _crear_tab_remitos(self):
    _rem_ensure_root(self)
    if hasattr(self, 'rem_nb'):
        return

    self.rem_cli_buscar_por = getattr(self, 'rem_cli_buscar_por', tk.StringVar(value='Todos'))
    self.rem_cli_buscar_var = getattr(self, 'rem_cli_buscar_var', tk.StringVar(value=''))
    self.rem_cliente_var = getattr(self, 'rem_cliente_var', tk.StringVar(value=''))
    self.rem_cliente_manual_var = getattr(self, 'rem_cliente_manual_var', tk.BooleanVar(value=False))
    self.rem_manual_nombre_var = getattr(self, 'rem_manual_nombre_var', tk.StringVar(value=''))
    self.rem_manual_cuit_var = getattr(self, 'rem_manual_cuit_var', tk.StringVar(value=''))
    self.rem_manual_tel_var = getattr(self, 'rem_manual_tel_var', tk.StringVar(value=''))
    self.rem_manual_dir_var = getattr(self, 'rem_manual_dir_var', tk.StringVar(value=''))
    self.rem_fecha_var = getattr(self, 'rem_fecha_var', tk.StringVar(value=hoy_str()))
    self.rem_numero_var = getattr(self, 'rem_numero_var', tk.StringVar(value=''))
    self.rem_obs_var = getattr(self, 'rem_obs_var', tk.StringVar(value=''))
    self.rem_modo_var = getattr(self, 'rem_modo_var', tk.StringVar(value='Solo entrega'))
    self.rem_usa_precios_var = getattr(self, 'rem_usa_precios_var', tk.BooleanVar(value=False))
    self.rem_mostrar_precios_pdf_var = getattr(self, 'rem_mostrar_precios_pdf_var', tk.BooleanVar(value=False))
    self.rem_permitir_negativo_var = getattr(self, 'rem_permitir_negativo_var', tk.BooleanVar(value=False))
    self.rem_pdf_historial_var = getattr(self, 'rem_pdf_historial_var', tk.BooleanVar(value=True))
    self.rem_dejar_abierto_var = getattr(self, 'rem_dejar_abierto_var', tk.BooleanVar(value=True))
    self.rem_abierto_sel_var = getattr(self, 'rem_abierto_sel_var', tk.StringVar(value=''))
    self.rem_abierto_info_var = getattr(self, 'rem_abierto_info_var', tk.StringVar(value=''))
    self.rem_lock_info_var = getattr(self, 'rem_lock_info_var', tk.StringVar(value='Estado de edición: sin remito abierto seleccionado.'))
    self.rem_codigo_var = getattr(self, 'rem_codigo_var', tk.StringVar(value=''))
    self.rem_desc_var = getattr(self, 'rem_desc_var', tk.StringVar(value=''))
    self.rem_unidad_var = getattr(self, 'rem_unidad_var', tk.StringVar(value='UNIDAD'))
    self.rem_cant_var = getattr(self, 'rem_cant_var', tk.StringVar(value='1'))
    self.rem_precio_var = getattr(self, 'rem_precio_var', tk.StringVar(value=''))
    self.rem_iva_var = getattr(self, 'rem_iva_var', tk.StringVar(value='0'))
    self.rem_total_var = getattr(self, 'rem_total_var', tk.StringVar(value='0,00'))
    self.rem_subtotal_var = getattr(self, 'rem_subtotal_var', tk.StringVar(value='0,00'))
    self.rem_iva_total_var = getattr(self, 'rem_iva_total_var', tk.StringVar(value='0,00'))
    self.rem_total_items_var = getattr(self, 'rem_total_items_var', tk.StringVar(value='0,00'))
    self.rem_items_actuales = list(getattr(self, 'rem_items_actuales', []) or [])
    self.rem_hist_buscar_var = getattr(self, 'rem_hist_buscar_var', tk.StringVar(value=''))
    self.rem_hist_sel_token = getattr(self, 'rem_hist_sel_token', None)
    self.rem_item_edit_info_var = getattr(self, 'rem_item_edit_info_var', tk.StringVar(value=''))
    self.rem_auditoria_info_var = getattr(self, 'rem_auditoria_info_var', tk.StringVar(value='Seleccioná un remito para ver su auditoría.'))
    self._rem_item_edit_ctx = getattr(self, '_rem_item_edit_ctx', {}) or {}

    frame = tk.Frame(self.notebook)
    self.notebook.add(frame, text='Remitos')
    nb = ttk.Notebook(frame)
    nb.pack(fill='both', expand=True, padx=8, pady=8)
    self.rem_nb = nb
    tab_nuevo = tk.Frame(nb)
    tab_hist = tk.Frame(nb)
    nb.add(tab_nuevo, text='Nuevo remito')
    nb.add(tab_hist, text='Historial por clientes')
    self._rem_main_tab_frame = frame
    self._rem_new_tab_frame = tab_nuevo
    self._rem_hist_tab_frame = tab_hist
    self._rem_dirty_flags = set()
    try:
        nb.bind('<<NotebookTabChanged>>', lambda _e: _rem_on_tab_visibility_changed(self), add='+')
    except Exception:
        pass
    try:
        self.notebook.bind('<<NotebookTabChanged>>', lambda _e: _rem_on_tab_visibility_changed(self), add='+')
    except Exception:
        pass

    busc = tk.LabelFrame(tab_nuevo, text='Buscar cliente de la lista')
    busc.pack(fill='x', padx=10, pady=6)
    busc.grid_columnconfigure(3, weight=1)
    tk.Label(busc, text='Buscar por').grid(row=0, column=0, sticky='w', padx=4, pady=6)
    cb_b = ttk.Combobox(busc, textvariable=self.rem_cli_buscar_por, values=['Todos', 'Nombre', 'CUIT', 'Teléfono', 'Dirección'], width=12, state='readonly')
    cb_b.grid(row=0, column=1, sticky='w', padx=4, pady=6)
    cb_b.bind('<<ComboboxSelected>>', lambda _e: _rem_filtrar_combo_clientes(self))
    tk.Label(busc, text='Texto').grid(row=0, column=2, sticky='w', padx=(10,4), pady=6)
    ent_b = tk.Entry(busc, textvariable=self.rem_cli_buscar_var, width=28)
    ent_b.grid(row=0, column=3, sticky='ew', padx=4, pady=6)
    self.rem_cli_buscar_var.trace_add('write', lambda *_: _rem_schedule_ui_job(self, 'filtrar_clientes', lambda: _rem_filtrar_combo_clientes(self), 140))
    tk.Button(busc, text='Mostrar todos', command=lambda: _rem_refrescar_combo_clientes(self)).grid(row=0, column=4, padx=4, pady=6)
    tk.Button(busc, text='Limpiar', command=lambda: _rem_limpiar_busqueda(self)).grid(row=0, column=5, padx=4, pady=6)

    cli_box = tk.LabelFrame(tab_nuevo, text='Cliente y tipo de remito')
    cli_box.pack(fill='x', padx=10, pady=6)
    cli_box.grid_columnconfigure(1, weight=1)
    tk.Label(cli_box, text='Cliente').grid(row=0, column=0, sticky='w', padx=4, pady=4)
    self.rem_combo = ttk.Combobox(cli_box, textvariable=self.rem_cliente_var, state='readonly', width=52)
    self.rem_combo.grid(row=0, column=1, sticky='ew', padx=4, pady=4)
    self.rem_combo.bind('<<ComboboxSelected>>', lambda _e: _rem_on_select_cliente(self, _e))
    tk.Checkbutton(cli_box, text='Cliente manual / casual', variable=self.rem_cliente_manual_var, command=lambda: _rem_update_manual_state(self)).grid(row=0, column=2, sticky='w', padx=8, pady=4)
    tk.Label(cli_box, text='Número').grid(row=1, column=0, sticky='w', padx=4, pady=4)
    tk.Entry(cli_box, textvariable=self.rem_numero_var, width=18).grid(row=1, column=1, sticky='w', padx=4, pady=4)
    tk.Label(cli_box, text='Fecha').grid(row=1, column=2, sticky='e', padx=(10,4), pady=4)
    tk.Entry(cli_box, textvariable=self.rem_fecha_var, width=14).grid(row=1, column=3, sticky='w', padx=4, pady=4)
    try:
        tk.Button(cli_box, text='📅', command=lambda: self._open_date_picker(self.rem_fecha_var)).grid(row=1, column=3, sticky='w', padx=(116,4), pady=4)
    except Exception:
        pass
    tk.Label(cli_box, text='Modo').grid(row=2, column=0, sticky='w', padx=4, pady=4)
    ttk.Combobox(cli_box, textvariable=self.rem_modo_var, values=['Solo entrega', 'A cuenta corriente'], width=18, state='readonly').grid(row=2, column=1, sticky='w', padx=4, pady=4)
    tk.Checkbutton(cli_box, text='Trabajar con precios', variable=self.rem_usa_precios_var).grid(row=3, column=0, sticky='w', padx=4, pady=4)
    tk.Checkbutton(cli_box, text='Mostrar precios en PDF', variable=self.rem_mostrar_precios_pdf_var).grid(row=3, column=1, sticky='w', padx=4, pady=4)
    tk.Checkbutton(cli_box, text='Permitir stock negativo', variable=self.rem_permitir_negativo_var).grid(row=3, column=2, sticky='w', padx=4, pady=4)
    tk.Checkbutton(cli_box, text='Dejar remito abierto', variable=self.rem_dejar_abierto_var).grid(row=3, column=3, sticky='w', padx=4, pady=4)
    tk.Label(cli_box, text='Remito abierto').grid(row=4, column=0, sticky='w', padx=4, pady=4)
    self.rem_abierto_combo = ttk.Combobox(cli_box, textvariable=self.rem_abierto_sel_var, state='readonly', width=52)
    self.rem_abierto_combo.grid(row=4, column=1, sticky='ew', padx=4, pady=4)
    self.rem_abierto_combo.bind('<<ComboboxSelected>>', lambda _e: _rem_on_select_remito_abierto(self, _e))
    tk.Label(cli_box, textvariable=self.rem_abierto_info_var, fg='#566573').grid(row=4, column=2, columnspan=2, sticky='w', padx=4, pady=4)
    tk.Button(cli_box, text='Reparar desde PDF', command=lambda: _rem_reparar_remito_abierto_desde_pdf(self)).grid(row=5, column=0, sticky='w', padx=4, pady=(0,4))
    tk.Label(cli_box, textvariable=self.rem_lock_info_var, fg='#884ea0').grid(row=5, column=1, columnspan=3, sticky='w', padx=4, pady=(0,4))

    manual = tk.LabelFrame(tab_nuevo, text='Cliente manual / casual')
    manual.pack(fill='x', padx=10, pady=6)
    self.rem_manual_frame = manual
    self._rem_manual_pack_kwargs = {'fill': 'x', 'padx': 10, 'pady': 6}
    manual.grid_columnconfigure(1, weight=1)
    manual.grid_columnconfigure(3, weight=1)
    tk.Label(manual, text='Nombre').grid(row=0, column=0, sticky='w', padx=4, pady=4)
    e1 = tk.Entry(manual, textvariable=self.rem_manual_nombre_var)
    e1.grid(row=0, column=1, sticky='ew', padx=4, pady=4)
    tk.Label(manual, text='CUIT').grid(row=0, column=2, sticky='w', padx=4, pady=4)
    e2 = tk.Entry(manual, textvariable=self.rem_manual_cuit_var)
    e2.grid(row=0, column=3, sticky='ew', padx=4, pady=4)
    tk.Label(manual, text='Teléfono').grid(row=1, column=0, sticky='w', padx=4, pady=4)
    e3 = tk.Entry(manual, textvariable=self.rem_manual_tel_var)
    e3.grid(row=1, column=1, sticky='ew', padx=4, pady=4)
    tk.Label(manual, text='Dirección').grid(row=1, column=2, sticky='w', padx=4, pady=4)
    e4 = tk.Entry(manual, textvariable=self.rem_manual_dir_var)
    e4.grid(row=1, column=3, sticky='ew', padx=4, pady=4)
    self._rem_manual_widgets = [e1, e2, e3, e4]
    try:
        self.rem_manual_nombre_var.trace_add('write', lambda *_: _rem_schedule_ui_job(self, 'combo_abiertos_manual', lambda: _rem_refrescar_combo_abiertos(self), 180))
        self.rem_manual_cuit_var.trace_add('write', lambda *_: _rem_schedule_ui_job(self, 'combo_abiertos_manual', lambda: _rem_refrescar_combo_abiertos(self), 180))
    except Exception:
        pass

    item_box = tk.LabelFrame(tab_nuevo, text='Ítems del remito')
    self.rem_item_box = item_box
    item_box.pack(fill='x', padx=10, pady=6)
    tk.Label(item_box, text='Código').grid(row=0, column=0, sticky='w', padx=4, pady=4)
    e_cod = tk.Entry(item_box, textvariable=self.rem_codigo_var, width=18)
    self.rem_codigo_entry = e_cod
    e_cod.grid(row=1, column=0, sticky='w', padx=4, pady=4)
    e_cod.bind('<KeyRelease>', lambda _e: _rem_schedule_autocompletar_producto(self))
    e_cod.bind('<Return>', lambda _e: _rem_autocompletar_producto(self, _e, source='codigo'))
    e_cod.bind('<FocusOut>', lambda _e: _rem_autocompletar_producto(self, _e, source='codigo'))
    tk.Label(item_box, text='Descripción').grid(row=0, column=1, sticky='w', padx=4, pady=4)
    e_desc = tk.Entry(item_box, textvariable=self.rem_desc_var, width=50)
    self.rem_desc_entry = e_desc
    e_desc.grid(row=1, column=1, sticky='ew', padx=4, pady=4)
    e_desc.bind('<Return>', lambda _e: _rem_autocompletar_producto(self, _e, source='descripcion'))
    e_desc.bind('<FocusOut>', lambda _e: _rem_autocompletar_producto(self, _e, source='descripcion'))
    tk.Label(item_box, text='Cantidad').grid(row=0, column=2, sticky='w', padx=4, pady=4)
    e_cant = tk.Entry(item_box, textvariable=self.rem_cant_var, width=10)
    self.rem_cant_entry = e_cant
    e_cant.grid(row=1, column=2, sticky='w', padx=4, pady=4)
    tk.Label(item_box, text='Unidad').grid(row=0, column=3, sticky='w', padx=4, pady=4)
    unidad_cb = ttk.Combobox(item_box, textvariable=self.rem_unidad_var, values=_rem_catalogo_unidades(self), width=14)
    self.rem_unidad_combo = unidad_cb
    unidad_cb.grid(row=1, column=3, sticky='w', padx=4, pady=4)
    tk.Label(item_box, text='Precio unit.').grid(row=0, column=4, sticky='w', padx=4, pady=4)
    e_precio = tk.Entry(item_box, textvariable=self.rem_precio_var, width=12)
    self.rem_precio_entry = e_precio
    e_precio.grid(row=1, column=4, sticky='w', padx=4, pady=4)
    tk.Label(item_box, text='IVA %').grid(row=0, column=5, sticky='w', padx=4, pady=4)
    iva_cb = ttk.Combobox(item_box, textvariable=self.rem_iva_var, values=['0', '10.5', '21', '27'], width=8, state='readonly')
    self.rem_iva_combo = iva_cb
    iva_cb.grid(row=1, column=5, sticky='w', padx=4, pady=4)
    tk.Button(item_box, text='Agregar ítem', command=lambda: _rem_agregar_item(self)).grid(row=1, column=6, sticky='w', padx=8, pady=4)
    self.rem_btn_mod_item = tk.Button(item_box, text='Modificar línea', command=lambda: _rem_accion_modificar_item(self), state='disabled')
    self.rem_btn_mod_item.grid(row=1, column=7, sticky='w', padx=4, pady=4)
    self.rem_btn_save_item = tk.Button(item_box, text='Guardar cambios línea', command=lambda: _rem_modificar_item(self), state='disabled')
    self.rem_btn_save_item.grid(row=1, column=8, sticky='w', padx=4, pady=4)
    tk.Button(item_box, text='Quitar ítem', command=lambda: _rem_quitar_item(self)).grid(row=1, column=9, sticky='w', padx=4, pady=4)
    self.rem_btn_cancel_mod_item = tk.Button(item_box, text='Cancelar edición', command=lambda: _rem_clear_item_edit(self), state='disabled')
    self.rem_btn_cancel_mod_item.grid(row=1, column=10, sticky='w', padx=4, pady=4)
    tk.Label(item_box, textvariable=self.rem_item_edit_info_var, fg='#566573').grid(row=2, column=0, columnspan=11, sticky='w', padx=4, pady=(0,4))
    item_box.grid_columnconfigure(1, weight=1)

    tree_box = tk.Frame(tab_nuevo)
    tree_box.pack(fill='both', expand=True, padx=10, pady=8)
    self.rem_items_tree = ttk.Treeview(tree_box, columns=('fecha', 'codigo', 'descripcion', 'unidad', 'cantidad', 'precio', 'iva_pct', 'neto', 'iva', 'total', 'stock_prev', 'stock_final'), show='headings', height=9)
    for col, txt, w in [
        ('fecha', 'Fecha', 95),
        ('codigo', 'Código', 120),
        ('descripcion', 'Descripción', 320),
        ('unidad', 'Unidad', 95),
        ('cantidad', 'Cant.', 80),
        ('precio', 'Precio unit.', 95),
        ('iva_pct', 'IVA%', 70),
        ('neto', 'Neto', 95),
        ('iva', 'IVA', 95),
        ('total', 'Total c/IVA', 105),
        ('stock_prev', 'Stock actual', 100),
        ('stock_final', 'Stock final', 100),
    ]:
        self.rem_items_tree.heading(col, text=txt)
        self.rem_items_tree.column(col, width=w)
    sb_y = ttk.Scrollbar(tree_box, orient='vertical', command=self.rem_items_tree.yview)
    sb_x = ttk.Scrollbar(tree_box, orient='horizontal', command=self.rem_items_tree.xview)
    self.rem_items_tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
    self.rem_items_tree.grid(row=0, column=0, sticky='nsew')
    self.rem_items_tree.bind('<Double-1>', lambda _e: _rem_cargar_item_para_modificar(self, _e))
    self.rem_items_tree.bind('<<TreeviewSelect>>', lambda _e: _rem_sync_edit_buttons(self))
    self.rem_items_tree.bind('<Button-3>', lambda _e: _rem_item_popup(self, _e))
    sb_y.grid(row=0, column=1, sticky='ns')
    sb_x.grid(row=1, column=0, sticky='ew')
    tree_box.rowconfigure(0, weight=1)
    tree_box.columnconfigure(0, weight=1)

    obs_box = tk.Frame(tab_nuevo)
    obs_box.pack(fill='x', padx=10, pady=(0,8))
    tk.Label(obs_box, text='Observaciones').pack(side='left')
    tk.Entry(obs_box, textvariable=self.rem_obs_var, width=80).pack(side='left', fill='x', expand=True, padx=6)
    tk.Checkbutton(obs_box, text='Incluir detalle de entregas en PDF', variable=self.rem_pdf_historial_var).pack(side='right', padx=6)

    footer = tk.Frame(tab_nuevo)
    footer.pack(fill='x', padx=10, pady=(0,10))
    tk.Button(footer, text='Guardar remito y PDF', command=lambda: _rem_guardar_y_pdf(self)).pack(side='left', padx=2)
    tk.Button(footer, text='Nuevo / limpiar', command=lambda: _rem_limpiar_formulario(self)).pack(side='left', padx=6)
    tk.Label(footer, text='Cantidad total:').pack(side='right')
    tk.Label(footer, textvariable=self.rem_total_items_var, font=('Segoe UI', 10, 'bold')).pack(side='right', padx=6)
    tk.Label(footer, text='Total c/IVA $').pack(side='right', padx=(16,0))
    tk.Label(footer, textvariable=self.rem_total_var, font=('Segoe UI', 10, 'bold')).pack(side='right', padx=6)
    tk.Label(footer, text='IVA $').pack(side='right', padx=(16,0))
    tk.Label(footer, textvariable=self.rem_iva_total_var, font=('Segoe UI', 10, 'bold')).pack(side='right', padx=6)
    tk.Label(footer, text='Neto $').pack(side='right', padx=(16,0))
    tk.Label(footer, textvariable=self.rem_subtotal_var, font=('Segoe UI', 10, 'bold')).pack(side='right', padx=6)

    # Historial
    pan = tk.PanedWindow(tab_hist, orient='horizontal')
    pan.pack(fill='both', expand=True, padx=10, pady=10)
    left = tk.Frame(pan)
    right = tk.Frame(pan)
    pan.add(left, minsize=240)
    pan.add(right)
    tk.Label(left, text='Clientes con remitos').pack(anchor='w')
    tk.Entry(left, textvariable=self.rem_hist_buscar_var, width=24).pack(fill='x', pady=(6,4))
    self.rem_hist_buscar_var.trace_add('write', lambda *_: _rem_schedule_ui_job(self, 'hist_clientes', lambda: _rem_refrescar_lista_hist_clientes(self), 160))
    self.rem_hist_cli_list = tk.Listbox(left, height=18)
    self.rem_hist_cli_list.pack(fill='both', expand=True)
    self.rem_hist_cli_list.bind('<<ListboxSelect>>', lambda _e: _rem_hist_on_select_cliente(self, _e))

    hist_paned = tk.PanedWindow(right, orient='vertical')
    hist_paned.pack(fill='both', expand=True)

    hist_box = tk.LabelFrame(hist_paned, text='Historial de remitos')
    hist_paned.add(hist_box, stretch='always', minsize=220)
    self.rem_hist_tree = ttk.Treeview(hist_box, columns=('numero', 'fecha', 'cliente', 'modo', 'total', 'estado', 'pdf'), show='headings')
    for col, txt, w in [
        ('numero', 'Número', 110),
        ('fecha', 'Fecha', 95),
        ('cliente', 'Cliente', 260),
        ('modo', 'Modo', 90),
        ('total', 'Total', 95),
        ('estado', 'Estado', 85),
        ('pdf', 'PDF', 260),
    ]:
        self.rem_hist_tree.heading(col, text=txt)
        # V_FIX_UI_PROFESIONAL: columnas de plata alineadas a la derecha.
        self.rem_hist_tree.column(col, width=w, anchor=("e" if col == "total" else "w"))
    # V_FIX_COLOR_PAGADOS: mismos colores que en Resúmenes de Cuenta y
    # Órdenes de Servicio.
    self.rem_hist_tree.tag_configure("gv_pagado", background="#C6EFCE")
    self.rem_hist_tree.tag_configure("gv_parcial", background="#FFF3B0")
    # V_FIX_UI_PROFESIONAL: rayado zebra sutil para leer mejor listas largas
    # (queda por debajo del color de pagado/parcial: ver _rem_hist_repintar_colores).
    self.rem_hist_tree.tag_configure("gv_zebra", background="#E4E9ED")
    # V_FIX_UI_PROFESIONAL: barra de totales al pie del historial (se arma
    # antes de empaquetar el árbol para que quede anclada abajo).
    self.rem_hist_totales_var = getattr(self, 'rem_hist_totales_var', tk.StringVar(value=''))
    tk.Label(hist_box, textvariable=self.rem_hist_totales_var, fg='#566573', font=('Segoe UI', 9, 'bold'), anchor='e').pack(side='bottom', fill='x', padx=6, pady=(2, 4))

    sby2 = ttk.Scrollbar(hist_box, orient='vertical', command=self.rem_hist_tree.yview)
    self.rem_hist_tree.configure(yscrollcommand=sby2.set)
    self.rem_hist_tree.pack(side='left', fill='both', expand=True)
    sby2.pack(side='right', fill='y')
    self.rem_hist_tree.bind('<Double-1>', lambda _e: _rem_open_pdf_hist(self, _e))
    self.rem_hist_tree.bind('<<TreeviewSelect>>', lambda _e: _rem_hist_on_select_row(self, _e))
    self.rem_hist_tree.bind('<Button-3>', lambda _e: _rem_hist_popup(self, _e))

    ent_box = tk.LabelFrame(hist_paned, text='Detalle de entregas')
    hist_paned.add(ent_box, stretch='always', minsize=150)
    self.rem_entregas_info_var = getattr(self, 'rem_entregas_info_var', tk.StringVar(value='Seleccioná un remito para ver sus entregas.'))
    tk.Label(ent_box, textvariable=self.rem_entregas_info_var, fg='#566573').pack(anchor='w', padx=6, pady=(6,2))
    ent_tree_box = tk.Frame(ent_box)
    ent_tree_box.pack(fill='both', expand=True, padx=6, pady=(0,6))
    self.rem_entregas_tree = ttk.Treeview(ent_tree_box, columns=('fecha', 'hora', 'usuario', 'origen', 'items', 'cantidad', 'total', 'detalle'), show='headings', height=7)
    for col, txt, w in [
        ('fecha', 'Fecha', 90),
        ('hora', 'Hora', 75),
        ('usuario', 'Usuario', 120),
        ('origen', 'Tipo', 80),
        ('items', 'Ítems', 55),
        ('cantidad', 'Cant.', 85),
        ('total', 'Total', 90),
        ('detalle', 'Detalle agregado', 520),
    ]:
        self.rem_entregas_tree.heading(col, text=txt)
        self.rem_entregas_tree.column(col, width=w)
    ent_sby = ttk.Scrollbar(ent_tree_box, orient='vertical', command=self.rem_entregas_tree.yview)
    ent_sbx = ttk.Scrollbar(ent_tree_box, orient='horizontal', command=self.rem_entregas_tree.xview)
    self.rem_entregas_tree.configure(yscrollcommand=ent_sby.set, xscrollcommand=ent_sbx.set)
    self.rem_entregas_tree.grid(row=0, column=0, sticky='nsew')
    ent_sby.grid(row=0, column=1, sticky='ns')
    ent_sbx.grid(row=1, column=0, sticky='ew')
    ent_tree_box.rowconfigure(0, weight=1)
    ent_tree_box.columnconfigure(0, weight=1)

    aud_box = tk.LabelFrame(hist_paned, text='Auditoría del remito')
    hist_paned.add(aud_box, stretch='always', minsize=140)
    tk.Label(aud_box, textvariable=self.rem_auditoria_info_var, fg='#566573').pack(anchor='w', padx=6, pady=(6,2))
    aud_tree_box = tk.Frame(aud_box)
    aud_tree_box.pack(fill='both', expand=True, padx=6, pady=(0,6))
    self.rem_auditoria_tree = ttk.Treeview(aud_tree_box, columns=('fecha', 'hora', 'usuario', 'resultado', 'accion', 'detalle'), show='headings', height=6)
    for col, txt, w in [
        ('fecha', 'Fecha', 90),
        ('hora', 'Hora', 75),
        ('usuario', 'Usuario', 120),
        ('resultado', 'Resultado', 85),
        ('accion', 'Acción', 180),
        ('detalle', 'Detalle', 480),
    ]:
        self.rem_auditoria_tree.heading(col, text=txt)
        self.rem_auditoria_tree.column(col, width=w)
    aud_sby = ttk.Scrollbar(aud_tree_box, orient='vertical', command=self.rem_auditoria_tree.yview)
    aud_sbx = ttk.Scrollbar(aud_tree_box, orient='horizontal', command=self.rem_auditoria_tree.xview)
    self.rem_auditoria_tree.configure(yscrollcommand=aud_sby.set, xscrollcommand=aud_sbx.set)
    self.rem_auditoria_tree.grid(row=0, column=0, sticky='nsew')
    aud_sby.grid(row=0, column=1, sticky='ns')
    aud_sbx.grid(row=1, column=0, sticky='ew')
    aud_tree_box.rowconfigure(0, weight=1)
    aud_tree_box.columnconfigure(0, weight=1)

    _rem_refrescar_combo_clientes(self)
    _rem_mark_dirty(self, 'hist_clientes', 'hist_tree', 'entregas', 'auditoria', 'lock_status')
    _rem_update_manual_state(self)
    _rem_refrescar_items_tree(self)
    _rem_refrescar_combo_abiertos(self)
    _rem_sync_init(self)
    _rem_schedule_ui_job(self, 'flush_dirty_remitos', lambda: _rem_flush_dirty_views(self, force=True), 120)


# ===== Binder =====

def bind_remitos_methods(app_cls):
    old_crear_tab_presupuestos = getattr(app_cls, '_crear_tab_presupuestos', None)
    old_crear_tab_facturacion = getattr(app_cls, '_crear_tab_facturacion', None)
    old_fac_build_data = getattr(app_cls, '_fac_build_data', None)
    old_fac_emitir_y_guardar = getattr(app_cls, '_fac_emitir_y_guardar', None)
    old_fac_guardar_pdf_sin_cae = getattr(app_cls, '_fac_guardar_pdf_sin_cae', None)
    old_fac_save_pending_record = getattr(app_cls, '_fac_save_pending_record', None)

    def _crear_tab_facturacion_wrapper(self, *args, **kwargs):
        snap_previo = _rem_facturacion_preparacion_snapshot(self)
        result = old_crear_tab_facturacion(self, *args, **kwargs) if callable(old_crear_tab_facturacion) else None
        try:
            if _rem_facturacion_snapshot_tiene_contenido(snap_previo):
                _rem_facturacion_restaurar_snapshot(self, snap_previo)
        except Exception:
            pass
        try:
            if not hasattr(self, 'fac_remito_ctx_frame') and hasattr(self, 'fac_tab_emit') and hasattr(self, 'fac_items_lf'):
                frame = tk.Frame(self.fac_tab_emit)
                self.fac_remito_ctx_frame = frame
                self._fac_remito_ctx_pack_kwargs = {'fill': 'x', 'padx': 10, 'pady': (0, 8)}
                self.fac_remito_ctx_var = tk.StringVar(value='')
                tk.Label(frame, textvariable=self.fac_remito_ctx_var, fg='#566573').pack(side='left')
                tk.Button(frame, text='Quitar vínculo', command=lambda: _rem_clear_factura_context(self)).pack(side='right')
                try:
                    frame.pack(fill='x', padx=10, pady=(0, 8), before=self.fac_items_lf)
                    frame.pack_forget()
                except Exception:
                    pass
            tree_hist = getattr(self, 'fac_hist_tree', None)
            if tree_hist is not None and not bool(getattr(self, '_fac_hist_remitos_popup_bound', False)):
                try:
                    tree_hist.bind('<Button-3>', lambda _e: _fac_hist_popup_remitos(self, _e))
                    self._fac_hist_remitos_popup_bound = True
                except Exception:
                    pass
            _rem_update_factura_context_ui(self)
        except Exception:
            pass
        return result

    def _fac_build_data_wrapper(self, cli, cae, cae_vto, nro, pto_vta):
        data = old_fac_build_data(self, cli, cae, cae_vto, nro, pto_vta) if callable(old_fac_build_data) else {}
        valid = _rem_validate_factura_context_before_emit(self)
        if isinstance(valid, dict) and valid.get('remitos'):
            rows = list(valid.get('remitos') or [])
            ids = [int(r.get('id') or 0) for r in rows if int(r.get('id') or 0) > 0]
            numeros = [str(r.get('numero', '') or '').strip() for r in rows if str(r.get('numero', '') or '').strip()]
            modos = [str(r.get('modo', '') or '').strip() for r in rows if str(r.get('modo', '') or '').strip()]
            # Campos nuevos: permiten varios remitos y facturas mixtas con items manuales/órdenes.
            data['origen_remitos_ids'] = ids
            data['origen_remitos_numeros'] = numeros
            data['origen_remitos_modos'] = modos
            data['origen_remitos'] = [
                {
                    'id': int(r.get('id') or 0),
                    'numero': str(r.get('numero', '') or ''),
                    'cliente': str(r.get('cliente_nombre', '') or ''),
                    'modo': str(r.get('modo', '') or ''),
                }
                for r in rows
            ]
            # No usamos origen_remito_id singular para esta preparación nueva: así no se
            # fuerza omisión global de stock y los items manuales siguen operando normal.
            data['origen_remito_id'] = 0
            data['origen_remito_numero'] = ', '.join(numeros)
            data['origen_remito_modo'] = modos[0] if len(set(modos)) == 1 and modos else ''
            data['omitir_stock_por_remito'] = False
            if any(str(m or '').strip().upper() == 'CTACTE' for m in modos):
                data['impactar_ctacte'] = False
                data['omitir_ctacte_por_remito'] = True
        return data

    def _fac_emitir_y_guardar_wrapper(self, *args, **kwargs):
        try:
            _rem_validate_factura_context_before_emit(self)
        except Exception as exc:
            messagebox.showwarning('Facturación', str(exc))
            return
        return old_fac_emitir_y_guardar(self, *args, **kwargs) if callable(old_fac_emitir_y_guardar) else None

    def _fac_guardar_pdf_sin_cae_wrapper(self, *args, **kwargs):
        try:
            _rem_validate_factura_context_before_emit(self)
        except Exception as exc:
            messagebox.showwarning('Facturación', str(exc))
            return
        return old_fac_guardar_pdf_sin_cae(self, *args, **kwargs) if callable(old_fac_guardar_pdf_sin_cae) else None

    def _fac_save_pending_record_wrapper(self, cli, *args, **kwargs):
        _rem_validate_factura_context_before_emit(self)
        return old_fac_save_pending_record(self, cli, *args, **kwargs) if callable(old_fac_save_pending_record) else {}

    app_cls._crear_tab_facturacion = _crear_tab_facturacion_wrapper
    app_cls._fac_build_data = _fac_build_data_wrapper
    app_cls._fac_emitir_y_guardar = _fac_emitir_y_guardar_wrapper
    app_cls._fac_guardar_pdf_sin_cae = _fac_guardar_pdf_sin_cae_wrapper
    app_cls._fac_save_pending_record = _fac_save_pending_record_wrapper

    def _crear_tab_presupuestos_wrapper(self, *args, **kwargs):
        try:
            if not hasattr(self, 'remitos') or not isinstance(getattr(self, 'remitos', None), dict):
                loader = getattr(self, '_repo_load_remitos', None)
                self.remitos = loader() if callable(loader) else _rem_default_payload()
        except Exception:
            self.remitos = _rem_default_payload()
        try:
            if not hasattr(self, 'rem_nb'):
                _crear_tab_remitos(self)
        except Exception as exc:
            try:
                log_exception('REMITOS', 'REMITOS_CREATE_TAB', exc)
            except Exception:
                pass
        if callable(old_crear_tab_presupuestos):
            return old_crear_tab_presupuestos(self, *args, **kwargs)
        return None

    app_cls._crear_tab_presupuestos = _crear_tab_presupuestos_wrapper
    app_cls._crear_tab_remitos = _crear_tab_remitos
    app_cls._rem_refrescar_combo_clientes = _rem_refrescar_combo_clientes
    app_cls._rem_filtrar_combo_clientes = _rem_filtrar_combo_clientes
    app_cls._rem_limpiar_busqueda = _rem_limpiar_busqueda
    app_cls._rem_refrescar_lista_hist_clientes = _rem_refrescar_lista_hist_clientes
    app_cls._rem_hist_refrescar = _rem_hist_refrescar
    app_cls._rem_hist_on_select_row = _rem_hist_on_select_row
    app_cls._rem_refresh_entregas_tree = _rem_refresh_entregas_tree
    app_cls._rem_refresh_auditoria_tree = _rem_refresh_auditoria_tree
    app_cls._rem_refresh_lock_status = _rem_refresh_lock_status
    app_cls._rem_guardar_y_pdf = _rem_guardar_y_pdf
    app_cls._rem_schedule_autocompletar_producto = _rem_schedule_autocompletar_producto
    app_cls._rem_autocompletar_producto = _rem_autocompletar_producto
    app_cls._rem_refrescar_combo_abiertos = _rem_refrescar_combo_abiertos
    app_cls._rem_sync_init = _rem_sync_init
    app_cls._rem_sync_tick = _rem_sync_tick
    app_cls._rem_cerrar_seleccionado = _rem_cerrar_seleccionado
    app_cls._rem_cargar_seleccionado_para_seguir = _rem_cargar_seleccionado_para_seguir
    app_cls._rem_enviar_pdf = _rem_enviar_pdf
    app_cls._rem_mostrar_pdf_en_carpeta = _rem_mostrar_pdf_en_carpeta
    app_cls._rem_open_pdf_hist = _rem_open_pdf_hist
    app_cls._rem_modificar_numero_seleccionado = _rem_modificar_numero_seleccionado
    app_cls._rem_reparar_remito_abierto_desde_pdf = _rem_reparar_remito_abierto_desde_pdf
    app_cls._rem_cargar_en_facturacion = _rem_cargar_en_facturacion
    app_cls._rem_factura_context_get = _rem_factura_context_get
    app_cls._rem_clear_factura_context = _rem_clear_factura_context
    app_cls._fac_eliminar_factura_seleccionada = _fac_eliminar_factura_seleccionada
    app_cls._fac_hist_popup_remitos = _fac_hist_popup_remitos
    return app_cls
