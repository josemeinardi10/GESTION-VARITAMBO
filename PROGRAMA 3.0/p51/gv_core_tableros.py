# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox

from openpyxl import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from gv_core_config import BASE_DIR
from gv_core_services import (
    compras_reporte_por_proveedor,
    compras_reporte_por_rubro,
    caja_resumen_operativo,
    bancos_reporte_movimientos,
    bancos_reporte_por_contraparte,
    stock_costos_resumen_ejecutivo,
    stock_costos_gerenciales_rubro,
    stock_costos_gerenciales_producto,
)
from gv_core_utils import fmt_money_es, hoy_str, parse_fecha_ddmmyyyy, safe_float, sanitize_name


TABLERO_CARPETA = os.path.join(BASE_DIR, 'REPORTES', 'TABLEROS_INTERNOS')


def _tb_rango_parse(self, parent=None):
    desde_txt = str(getattr(self, '_tb_desde_var', tk.StringVar(value='')).get() or '').strip()
    hasta_txt = str(getattr(self, '_tb_hasta_var', tk.StringVar(value='')).get() or '').strip()
    if desde_txt and parse_fecha_ddmmyyyy(desde_txt) is None:
        messagebox.showwarning('Tableros internos', 'La fecha desde debe estar en formato DD/MM/AAAA.', parent=parent)
        return None
    if hasta_txt and parse_fecha_ddmmyyyy(hasta_txt) is None:
        messagebox.showwarning('Tableros internos', 'La fecha hasta debe estar en formato DD/MM/AAAA.', parent=parent)
        return None
    desde_dt = parse_fecha_ddmmyyyy(desde_txt) if desde_txt else None
    hasta_dt = parse_fecha_ddmmyyyy(hasta_txt) if hasta_txt else None
    if desde_dt is not None and hasta_dt is not None and desde_dt > hasta_dt:
        messagebox.showwarning('Tableros internos', 'La fecha desde no puede ser mayor que la fecha hasta.', parent=parent)
        return None
    return {
        'fecha_desde': desde_txt,
        'fecha_hasta': hasta_txt,
    }


def _tb_facturas_norm(self, fecha_desde: str = '', fecha_hasta: str = '') -> list[dict]:
    try:
        data = self._fac_rep_data_source()
    except Exception:
        data = getattr(self, 'facturas', {}) or {}
    recs = []
    recs.extend(list((data.get('consumidor_final', []) or [])))
    for lst in (data.get('clientes', {}) or {}).values():
        recs.extend(list(lst or []))

    desde_dt = parse_fecha_ddmmyyyy(str(fecha_desde or '').strip()) if str(fecha_desde or '').strip() else None
    hasta_dt = parse_fecha_ddmmyyyy(str(fecha_hasta or '').strip()) if str(fecha_hasta or '').strip() else None

    rows = []
    for rec in recs:
        if not isinstance(rec, dict):
            continue
        fecha = str(rec.get('fecha', '') or '').strip()
        fecha_dt = parse_fecha_ddmmyyyy(fecha)
        if fecha_dt is None:
            continue
        if desde_dt is not None and fecha_dt < desde_dt:
            continue
        if hasta_dt is not None and fecha_dt > hasta_dt:
            continue
        tipo = str(rec.get('tipo', '') or '').strip()
        tipo_low = tipo.lower()
        signo = -1.0 if ('nota de crédito' in tipo_low or 'nota de credito' in tipo_low) else 1.0
        total = safe_float(rec.get('total', 0)) * signo
        neto_raw = rec.get('neto', None)
        iva_raw = rec.get('iva', None)
        neto = safe_float(neto_raw) * signo if neto_raw not in (None, '') else 0.0
        iva = safe_float(iva_raw) * signo if iva_raw not in (None, '') else (total - neto)
        if abs(neto) < 1e-9 and abs(total) > 1e-9:
            neto = total - iva
        cliente = str(rec.get('cliente', '') or '').strip() or 'CONSUMIDOR FINAL'
        items = list(rec.get('items') or [])
        unidades = 0.0
        for it in items:
            unidades += safe_float((it or {}).get('qty', (it or {}).get('cantidad', 0))) * signo
        cae = str(rec.get('cae', '') or '').strip()
        sync = str(rec.get('sync_status', rec.get('sync_estado', '')) or '').strip()
        resultado = str(rec.get('resultado', '') or '').strip()
        afip = bool(rec.get('afip', False)) or bool(cae)
        pendiente_afip = (not afip) or ('pend' in sync.lower()) or (resultado and resultado.upper() not in ('A', 'APROBADO', 'OK'))
        rows.append({
            'fecha': fecha,
            'fecha_dt': fecha_dt,
            'tipo': tipo,
            'cliente': cliente,
            'numero': f"{str(rec.get('pto_vta', '') or '').zfill(4)}-{str(rec.get('nro', '') or '').zfill(8)}",
            'neto': neto,
            'iva': iva,
            'total': total,
            'unidades': unidades,
            'pendiente_afip': bool(pendiente_afip),
            'cae': cae,
            'items': items,
            'record': rec,
        })
    rows.sort(key=lambda x: (x['fecha_dt'], x['numero']))
    return rows


def _tb_cfg_tree(self, tree, spec):
    cols = [c[0] for c in spec]
    tree.configure(columns=cols, show='headings')
    for col, title, width, anchor in spec:
        tree.heading(col, text=title)
        tree.column(col, width=width, anchor=anchor, stretch=True)


def _tb_clear_tree(tree):
    try:
        tree.delete(*tree.get_children())
    except Exception:
        pass


def _tb_set_export(self, *, headers, rows, slug, resumen_lineas, payload):
    self._tb_export_headers = list(headers or [])
    self._tb_export_rows = [list(r) for r in list(rows or [])]
    self._tb_export_slug = str(slug or 'tablero')
    self._tb_export_resumen_lineas = list(resumen_lineas or [])
    self._tb_export_payload = payload if isinstance(payload, dict) else {}


def _tb_render_comercial(self, silent=True):
    filtros = self._tb_rango_parse(getattr(self, '_tb_win', None))
    if filtros is None:
        return
    rows = self._tb_facturas_norm(**filtros)
    tree = self._tb_tree_comercial
    spec = [
        ('seccion', 'SECCIÓN', 110, 'w'),
        ('clave', 'CLAVE', 150, 'w'),
        ('detalle', 'DETALLE', 280, 'w'),
        ('cantidad', 'CANTIDAD', 90, 'e'),
        ('neto', 'NETO', 120, 'e'),
        ('total', 'TOTAL', 120, 'e'),
    ]
    self._tb_cfg_tree(tree, spec)
    _tb_clear_tree(tree)

    ag_cli = {}
    ag_prod = {}
    total = 0.0
    neto_total = 0.0
    iva_total = 0.0
    unidades_total = 0.0
    pendientes_afip = 0
    for row in rows:
        total += safe_float(row.get('total', 0))
        neto_total += safe_float(row.get('neto', 0))
        iva_total += safe_float(row.get('iva', 0))
        unidades_total += safe_float(row.get('unidades', 0))
        if row.get('pendiente_afip'):
            pendientes_afip += 1
        cliente = str(row.get('cliente', '') or '').strip() or 'CONSUMIDOR FINAL'
        g = ag_cli.setdefault(cliente, {'cliente': cliente, 'cbtes': 0, 'unidades': 0.0, 'neto': 0.0, 'total': 0.0})
        g['cbtes'] += 1
        g['unidades'] += safe_float(row.get('unidades', 0))
        g['neto'] += safe_float(row.get('neto', 0))
        g['total'] += safe_float(row.get('total', 0))
        rec = row.get('record') or {}
        iva_general = safe_float(rec.get('iva_pct', 0))
        for it in list(rec.get('items') or []):
            codigo = str((it or {}).get('codigo', '') or '').strip()
            descripcion = str((it or {}).get('desc', (it or {}).get('descripcion', '')) or '').strip()
            clave = (codigo, descripcion)
            gp = ag_prod.setdefault(clave, {'codigo': codigo, 'descripcion': descripcion, 'cantidad': 0.0, 'neto': 0.0, 'total': 0.0})
            qty = safe_float((it or {}).get('qty', (it or {}).get('cantidad', 0)))
            unit = safe_float((it or {}).get('unit', (it or {}).get('precio_unitario', 0)))
            iva_pct = (it or {}).get('iva_pct', None)
            iva_pct = safe_float(iva_pct) if iva_pct not in (None, '') else iva_general
            neto_line = qty * unit
            total_line = neto_line * (1.0 + iva_pct / 100.0)
            signo = -1.0 if safe_float(row.get('total', 0)) < 0 else 1.0
            gp['cantidad'] += qty * signo
            gp['neto'] += neto_line * signo
            gp['total'] += total_line * signo

    export_rows = []
    idx = 0
    top_cli = sorted(ag_cli.values(), key=lambda x: (-safe_float(x['total']), x['cliente'].casefold()))[:10]
    for item in top_cli:
        vals = (
            'Clientes',
            item['cliente'],
            f"Comprobantes: {int(item['cbtes'])} | Unidades: {safe_float(item['unidades']):.2f}",
            str(int(item['cbtes'])),
            '$ ' + fmt_money_es(safe_float(item['neto'])),
            '$ ' + fmt_money_es(safe_float(item['total'])),
        )
        tree.insert('', 'end', iid=f'tbc_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    top_prod = sorted(ag_prod.values(), key=lambda x: (-safe_float(x['total']), x['descripcion'].casefold()))[:10]
    for item in top_prod:
        vals = (
            'Productos',
            item['codigo'],
            item['descripcion'],
            f"{safe_float(item['cantidad']):.2f}",
            '$ ' + fmt_money_es(safe_float(item['neto'])),
            '$ ' + fmt_money_es(safe_float(item['total'])),
        )
        tree.insert('', 'end', iid=f'tbc_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1

    resumen_lineas = [
        f"Comprobantes: {len(rows)}",
        f"Clientes: {len(ag_cli)}",
        f"Unidades: {unidades_total:.2f}",
        f"Neto: $ {fmt_money_es(neto_total)}",
        f"IVA: $ {fmt_money_es(iva_total)}",
        f"Total: $ {fmt_money_es(total)}",
        f"Pendientes AFIP: {pendientes_afip}",
    ]
    self._tb_resumen_var.set(' | '.join(resumen_lineas))
    payload = {
        'tablero': 'comercial',
        'filtros': filtros,
        'resumen': {
            'comprobantes': len(rows),
            'clientes': len(ag_cli),
            'unidades': unidades_total,
            'neto': neto_total,
            'iva': iva_total,
            'total': total,
            'pendientes_afip': pendientes_afip,
        },
        'top_clientes': top_cli,
        'top_productos': top_prod,
    }
    self._tb_set_export(headers=[x[1] for x in spec], rows=export_rows, slug='tablero_comercial', resumen_lineas=resumen_lineas, payload=payload)
    if not silent:
        messagebox.showinfo('Tableros internos', f"Tablero comercial generado.\n\nComprobantes: {len(rows)}\nTotal: $ {fmt_money_es(total)}", parent=getattr(self, '_tb_win', None))


def _tb_render_compras(self, silent=True):
    filtros = self._tb_rango_parse(getattr(self, '_tb_win', None))
    if filtros is None:
        return
    prov = compras_reporte_por_proveedor(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], proveedor='Todos', rubro='Todos')
    rub = compras_reporte_por_rubro(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], proveedor='Todos', rubro='Todos')
    tree = self._tb_tree_compras
    spec = [
        ('seccion', 'SECCIÓN', 110, 'w'),
        ('clave', 'CLAVE', 220, 'w'),
        ('detalle', 'DETALLE', 220, 'w'),
        ('cantidad', 'CANTIDAD', 90, 'e'),
        ('base', 'BASE', 120, 'e'),
        ('total', 'TOTAL', 120, 'e'),
    ]
    self._tb_cfg_tree(tree, spec)
    _tb_clear_tree(tree)
    export_rows = []
    idx = 0
    top_prov = list(prov.get('rows') or [])[:10]
    for row in top_prov:
        vals = (
            'Proveedores',
            row.get('proveedor', ''),
            f"Compras: {int(row.get('compras', 0) or 0)} | Pedidos: {int(row.get('pedidos', 0) or 0)}",
            f"{safe_float(row.get('cantidad', 0)):.2f}",
            '$ ' + fmt_money_es(safe_float(row.get('costo_base', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('costo_total', 0))),
        )
        tree.insert('', 'end', iid=f'tbp_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    top_rub = list(rub.get('rows') or [])[:10]
    for row in top_rub:
        vals = (
            'Rubros',
            row.get('rubro', ''),
            f"Compras: {int(row.get('compras', 0) or 0)} | Productos: {int(row.get('productos', 0) or 0)}",
            f"{safe_float(row.get('cantidad', 0)):.2f}",
            '$ ' + fmt_money_es(safe_float(row.get('costo_base', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('costo_total', 0))),
        )
        tree.insert('', 'end', iid=f'tbp_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    resumen_lineas = [
        f"Compras: {int(prov.get('cantidad_compras', 0) or 0)}",
        f"Proveedores: {int(prov.get('cantidad_proveedores', 0) or 0)}",
        f"Rubros: {int(rub.get('cantidad_rubros', 0) or 0)}",
        f"Base: $ {fmt_money_es(safe_float(prov.get('costo_base', 0)))}",
        f"IVA: $ {fmt_money_es(safe_float(prov.get('iva_total', 0)))}",
        f"Total: $ {fmt_money_es(safe_float(prov.get('costo_total', 0)))}",
    ]
    self._tb_resumen_var.set(' | '.join(resumen_lineas))
    payload = {
        'tablero': 'compras',
        'filtros': filtros,
        'resumen': {
            'compras': int(prov.get('cantidad_compras', 0) or 0),
            'proveedores': int(prov.get('cantidad_proveedores', 0) or 0),
            'rubros': int(rub.get('cantidad_rubros', 0) or 0),
            'base': safe_float(prov.get('costo_base', 0)),
            'iva': safe_float(prov.get('iva_total', 0)),
            'total': safe_float(prov.get('costo_total', 0)),
        },
        'top_proveedores': top_prov,
        'top_rubros': top_rub,
    }
    self._tb_set_export(headers=[x[1] for x in spec], rows=export_rows, slug='tablero_compras', resumen_lineas=resumen_lineas, payload=payload)
    if not silent:
        messagebox.showinfo('Tableros internos', f"Tablero de compras generado.\n\nCompras: {int(prov.get('cantidad_compras', 0) or 0)}\nTotal: $ {fmt_money_es(safe_float(prov.get('costo_total', 0)))}", parent=getattr(self, '_tb_win', None))


def _tb_render_finanzas(self, silent=True):
    filtros = self._tb_rango_parse(getattr(self, '_tb_win', None))
    if filtros is None:
        return
    caja = caja_resumen_operativo(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'])
    bancos = bancos_reporte_por_contraparte(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'])
    movs = bancos_reporte_movimientos(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'])
    tree = self._tb_tree_finanzas
    spec = [
        ('seccion', 'SECCIÓN', 120, 'w'),
        ('clave', 'CLAVE', 220, 'w'),
        ('detalle', 'DETALLE', 220, 'w'),
        ('ingresos', 'INGRESOS', 120, 'e'),
        ('egresos', 'EGRESOS', 120, 'e'),
        ('neto', 'NETO', 120, 'e'),
    ]
    self._tb_cfg_tree(tree, spec)
    _tb_clear_tree(tree)
    export_rows = []
    idx = 0
    for row in list(caja.get('rows') or [])[:10]:
        vals = (
            'Caja',
            row.get('categoria', ''),
            f"Movimientos: {int(row.get('movimientos', 0) or 0)}",
            '$ ' + fmt_money_es(safe_float(row.get('ingresos', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('egresos', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('neto', 0))),
        )
        tree.insert('', 'end', iid=f'tbf_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    for row in list(bancos.get('rows') or [])[:10]:
        vals = (
            'Bancos',
            row.get('contraparte', ''),
            f"Movimientos: {int(row.get('movimientos', 0) or 0)} | Formas: {', '.join(list(row.get('formas', []) or []))}",
            '$ ' + fmt_money_es(safe_float(row.get('ingresos', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('egresos', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('neto', 0))),
        )
        tree.insert('', 'end', iid=f'tbf_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    resumen_lineas = [
        f"Caja ingresos: $ {fmt_money_es(safe_float(caja.get('ingresos_total', 0)))}",
        f"Caja egresos: $ {fmt_money_es(safe_float(caja.get('egresos_total', 0)))}",
        f"Caja saldo final: $ {fmt_money_es(safe_float(caja.get('saldo_final', 0)))}",
        f"Bancos ingresos: $ {fmt_money_es(safe_float(movs.get('ingresos_total', 0)))}",
        f"Bancos egresos: $ {fmt_money_es(safe_float(movs.get('egresos_total', 0)))}",
        f"Bancos neto: $ {fmt_money_es(safe_float(movs.get('neto_total', 0)))}",
    ]
    self._tb_resumen_var.set(' | '.join(resumen_lineas))
    payload = {
        'tablero': 'finanzas',
        'filtros': filtros,
        'resumen': {
            'caja': {
                'movimientos': int(caja.get('cantidad_movimientos', 0) or 0),
                'ingresos': safe_float(caja.get('ingresos_total', 0)),
                'egresos': safe_float(caja.get('egresos_total', 0)),
                'saldo_final': safe_float(caja.get('saldo_final', 0)),
                'saldo_actual': safe_float(caja.get('saldo_actual_total', 0)),
            },
            'bancos': {
                'movimientos': int(movs.get('cantidad_movimientos', 0) or 0),
                'ingresos': safe_float(movs.get('ingresos_total', 0)),
                'egresos': safe_float(movs.get('egresos_total', 0)),
                'neto': safe_float(movs.get('neto_total', 0)),
            },
        },
        'caja_categorias': list(caja.get('rows') or [])[:10],
        'bancos_contrapartes': list(bancos.get('rows') or [])[:10],
    }
    self._tb_set_export(headers=[x[1] for x in spec], rows=export_rows, slug='tablero_finanzas', resumen_lineas=resumen_lineas, payload=payload)
    if not silent:
        messagebox.showinfo('Tableros internos', f"Tablero financiero generado.\n\nCaja saldo final: $ {fmt_money_es(safe_float(caja.get('saldo_final', 0)))}\nBancos neto: $ {fmt_money_es(safe_float(movs.get('neto_total', 0)))}", parent=getattr(self, '_tb_win', None))


def _tb_render_stock(self, silent=True):
    filtros = self._tb_rango_parse(getattr(self, '_tb_win', None))
    if filtros is None:
        return
    resumen = stock_costos_resumen_ejecutivo(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], rubro='Todos', incluir_inactivos=False, estado='Activos')
    rubros = stock_costos_gerenciales_rubro(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], rubro='Todos', incluir_inactivos=False, estado='Activos')
    productos = stock_costos_gerenciales_producto(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], rubro='Todos', incluir_inactivos=False, estado='Activos')
    tree = self._tb_tree_stock
    spec = [
        ('seccion', 'SECCIÓN', 110, 'w'),
        ('clave', 'CLAVE', 220, 'w'),
        ('detalle', 'DETALLE', 240, 'w'),
        ('stock', 'STOCK', 90, 'e'),
        ('valor', 'VALOR', 120, 'e'),
        ('extra', 'EXTRA', 120, 'e'),
    ]
    self._tb_cfg_tree(tree, spec)
    _tb_clear_tree(tree)
    export_rows = []
    idx = 0
    for row in list(rubros.get('rows') or [])[:8]:
        vals = (
            'Rubros',
            row.get('rubro', ''),
            f"Productos: {int(row.get('productos', 0) or 0)} | Ventas: {safe_float(row.get('ventas_unidades_periodo', 0)):.2f}",
            f"{safe_float(row.get('stock_actual', 0)):.2f}",
            '$ ' + fmt_money_es(safe_float(row.get('valor_stock', 0))),
            '$ ' + fmt_money_es(safe_float(row.get('margen_stock_estimado', 0))),
        )
        tree.insert('', 'end', iid=f'tbs_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    for row in list(productos.get('rows') or [])[:8]:
        vals = (
            'Productos',
            row.get('codigo_interno', ''),
            row.get('descripcion', ''),
            f"{safe_float(row.get('stock_actual', 0)):.2f}",
            '$ ' + fmt_money_es(safe_float(row.get('valor_stock', 0))),
            f"Rot. {safe_float(row.get('rotacion_aprox', 0)):.2f}",
        )
        tree.insert('', 'end', iid=f'tbs_{idx}', values=vals)
        export_rows.append(vals)
        idx += 1
    ind = {str(r.get('indicador', '') or '').strip().casefold(): safe_float(r.get('valor', 0)) for r in list(resumen.get('rows') or [])}
    resumen_lineas = [
        f"Productos: {int(ind.get('productos analizados', 0) or 0)}",
        f"Stock: {safe_float(resumen.get('stock_total', 0)):.2f}",
        f"Valorizado: $ {fmt_money_es(safe_float(resumen.get('valor_stock_total', 0)))}",
        f"Margen stock: $ {fmt_money_es(safe_float(resumen.get('margen_stock_total', 0)))}",
        f"Faltantes: {int(ind.get('productos faltantes', 0) or 0)}",
        f"Bajo mínimo: {int(ind.get('productos bajo mínimo', ind.get('productos bajo minimo', 0)) or 0)}",
        f"Sobrestock: {int(ind.get('productos con sobrestock', 0) or 0)}",
        f"Sin movimiento: {int(ind.get('productos sin movimiento', 0) or 0)}",
    ]
    self._tb_resumen_var.set(' | '.join(resumen_lineas))
    payload = {
        'tablero': 'stock_costos',
        'filtros': filtros,
        'resumen': resumen,
        'rubros_top': list(rubros.get('rows') or [])[:8],
        'productos_top': list(productos.get('rows') or [])[:8],
    }
    self._tb_set_export(headers=[x[1] for x in spec], rows=export_rows, slug='tablero_stock_costos', resumen_lineas=resumen_lineas, payload=payload)
    if not silent:
        messagebox.showinfo('Tableros internos', f"Tablero de stock y costos generado.\n\nProductos: {int(resumen.get('cantidad_productos', 0) or 0)}\nValorizado: $ {fmt_money_es(safe_float(resumen.get('valor_stock_total', 0)))}", parent=getattr(self, '_tb_win', None))


def _tb_generar(self, silent=True):
    nb = getattr(self, '_tb_nb', None)
    if nb is None:
        return
    tab_id = nb.select()
    txt = nb.tab(tab_id, 'text') if tab_id else 'Comercial'
    if 'Compra' in txt:
        self._tb_render_compras(silent=silent)
    elif 'Caja' in txt or 'Bancos' in txt:
        self._tb_render_finanzas(silent=silent)
    elif 'Stock' in txt or 'Costos' in txt:
        self._tb_render_stock(silent=silent)
    else:
        self._tb_render_comercial(silent=silent)


def _tb_export_excel(self):
    rows = list(getattr(self, '_tb_export_rows', []) or [])
    if not rows:
        messagebox.showwarning('Tableros internos', 'No hay datos para exportar.', parent=getattr(self, '_tb_win', None))
        return
    os.makedirs(TABLERO_CARPETA, exist_ok=True)
    slug = sanitize_name(str(getattr(self, '_tb_export_slug', 'tablero')).replace(' ', '_')) or 'tablero'
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(TABLERO_CARPETA, f'{slug}_{ts}.xlsx')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Tablero'
    headers = list(getattr(self, '_tb_export_headers', []) or [])
    ws.append(headers)
    for row in rows:
        ws.append(list(row))
    wb.save(path)
    messagebox.showinfo('Tableros internos', 'Excel guardado en:\n\n' + path, parent=getattr(self, '_tb_win', None))


def _tb_export_json(self):
    payload = dict(getattr(self, '_tb_export_payload', {}) or {})
    if not payload:
        messagebox.showwarning('Tableros internos', 'No hay datos para exportar.', parent=getattr(self, '_tb_win', None))
        return
    os.makedirs(TABLERO_CARPETA, exist_ok=True)
    slug = sanitize_name(str(getattr(self, '_tb_export_slug', 'tablero')).replace(' ', '_')) or 'tablero'
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(TABLERO_CARPETA, f'{slug}_{ts}.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, default=str)
    messagebox.showinfo('Tableros internos', 'JSON guardado en:\n\n' + path, parent=getattr(self, '_tb_win', None))


def _tb_export_pdf(self):
    rows = list(getattr(self, '_tb_export_rows', []) or [])
    if not rows:
        messagebox.showwarning('Tableros internos', 'No hay datos para exportar.', parent=getattr(self, '_tb_win', None))
        return
    os.makedirs(TABLERO_CARPETA, exist_ok=True)
    slug = sanitize_name(str(getattr(self, '_tb_export_slug', 'tablero')).replace(' ', '_')) or 'tablero'
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(TABLERO_CARPETA, f'{slug}_{ts}.pdf')

    doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=10*mm, rightMargin=10*mm, topMargin=10*mm, bottomMargin=10*mm)
    styles = getSampleStyleSheet()
    story = []
    title = str(getattr(self, '_tb_export_slug', 'tablero')).replace('_', ' ').upper()
    story.append(Paragraph(f'<b>{title}</b>', styles['Title']))
    story.append(Spacer(1, 4))
    filtros = self._tb_rango_parse(None) or {'fecha_desde': '', 'fecha_hasta': ''}
    story.append(Paragraph(f"Desde: {filtros.get('fecha_desde', '') or '-'} &nbsp;&nbsp;&nbsp; Hasta: {filtros.get('fecha_hasta', '') or '-'} &nbsp;&nbsp;&nbsp; Generado: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", styles['Normal']))
    story.append(Spacer(1, 4))
    for linea in list(getattr(self, '_tb_export_resumen_lineas', []) or []):
        story.append(Paragraph(str(linea), styles['Normal']))
    story.append(Spacer(1, 6))
    headers = list(getattr(self, '_tb_export_headers', []) or [])
    col_count = max(1, len(headers))
    usable = landscape(A4)[0] - 20*mm
    colw = [usable / col_count] * col_count
    # Tamaño de letra chico porque las columnas de un tablero suelen ser
    # angostas; envuelto en Paragraph para que el texto largo pase a una
    # segunda línea en vez de salirse de la columna.
    from xml.sax.saxutils import escape as _tb_escape
    celda_tb = ParagraphStyle('tb_celda', parent=styles['Normal'], fontSize=7.5, leading=9)
    header_tb = ParagraphStyle('tb_header', parent=celda_tb, fontName='Helvetica-Bold')
    data = [[Paragraph(_tb_escape(str(h if h is not None else '')), header_tb) for h in headers]]
    for row in rows:
        data.append([Paragraph(_tb_escape('' if x is None else str(x)), celda_tb) for x in row])
    table = Table(data, colWidths=colw, repeatRows=1)
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d9e2f3')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
        ('GRID', (0, 0), (-1, -1), 0.25, colors.grey),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.whitesmoke, colors.lightgrey]),
    ]))
    story.append(table)
    doc.build(story)
    messagebox.showinfo('Tableros internos', 'PDF guardado en:\n\n' + path, parent=getattr(self, '_tb_win', None))


def _fac_ver_tableros_internos(self):
    prev = getattr(self, '_tb_win', None)
    try:
        if prev is not None and prev.winfo_exists():
            prev.lift()
            prev.focus_force()
            return
    except Exception:
        pass

    win = tk.Toplevel(self)
    win.title('Tableros internos y exportaciones')
    win.geometry('1280x760')
    win.minsize(1040, 620)
    self._tb_win = win

    cab = tk.Frame(win)
    cab.pack(fill='x', padx=10, pady=(10, 4))
    tk.Label(cab, text='PRO_09 Paso 9F - exportaciones Excel / PDF / JSON y tableros internos', font=('Arial', 10, 'bold'), anchor='w').pack(side='left')

    filtros = tk.LabelFrame(win, text='Filtros y acciones')
    filtros.pack(fill='x', padx=10, pady=(0, 8))
    hoy = hoy_str()
    try:
        hdt = parse_fecha_ddmmyyyy(hoy)
        inicio_mes = hdt.replace(day=1).strftime('%d/%m/%Y') if hdt else hoy
    except Exception:
        inicio_mes = hoy
    self._tb_desde_var = tk.StringVar(value=inicio_mes)
    self._tb_hasta_var = tk.StringVar(value=hoy)

    tk.Label(filtros, text='Desde:').grid(row=0, column=0, sticky='w', padx=6, pady=4)
    tk.Entry(filtros, textvariable=self._tb_desde_var, width=12).grid(row=0, column=1, sticky='w', padx=6, pady=4)
    tk.Label(filtros, text='Hasta:').grid(row=0, column=2, sticky='w', padx=6, pady=4)
    tk.Entry(filtros, textvariable=self._tb_hasta_var, width=12).grid(row=0, column=3, sticky='w', padx=6, pady=4)
    acciones = tk.Frame(filtros)
    acciones.grid(row=0, column=4, columnspan=6, sticky='w', padx=6, pady=4)
    tk.Button(acciones, text='Este mes', command=lambda: [self._tb_desde_var.set(inicio_mes), self._tb_hasta_var.set(hoy), self._tb_generar(True)]).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Limpiar fechas', command=lambda: [self._tb_desde_var.set(''), self._tb_hasta_var.set(''), self._tb_generar(True)]).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Generar', command=lambda: self._tb_generar(False)).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Exportar Excel', command=self._tb_export_excel).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Exportar PDF', command=self._tb_export_pdf).pack(side='left', padx=(0, 6))
    tk.Button(acciones, text='Exportar JSON', command=self._tb_export_json).pack(side='left')
    filtros.columnconfigure(4, weight=1)

    nb = ttk.Notebook(win)
    nb.pack(fill='both', expand=True, padx=10, pady=(0, 8))
    self._tb_nb = nb

    def _mk_tab(title):
        tab = tk.Frame(nb)
        nb.add(tab, text=title)
        body = tk.Frame(tab)
        body.pack(fill='both', expand=True, padx=6, pady=6)
        tree = ttk.Treeview(body, columns=(), show='headings')
        ysb = ttk.Scrollbar(body, orient='vertical', command=tree.yview)
        xsb = ttk.Scrollbar(body, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        tree.grid(row=0, column=0, sticky='nsew')
        ysb.grid(row=0, column=1, sticky='ns')
        xsb.grid(row=1, column=0, sticky='ew')
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        return tab, tree

    _, self._tb_tree_comercial = _mk_tab('Comercial')
    _, self._tb_tree_compras = _mk_tab('Compras')
    _, self._tb_tree_finanzas = _mk_tab('Caja y bancos')
    _, self._tb_tree_stock = _mk_tab('Stock y costos')

    foot = tk.Frame(win)
    foot.pack(fill='x', padx=10, pady=(0, 10))
    self._tb_resumen_var = tk.StringVar(value='Tablero sin generar')
    tk.Label(foot, textvariable=self._tb_resumen_var, anchor='w', font=('Segoe UI', 10, 'bold')).pack(side='left')

    self._tb_export_headers = []
    self._tb_export_rows = []
    self._tb_export_slug = 'tablero'
    self._tb_export_resumen_lineas = []
    self._tb_export_payload = {}

    self._tb_nb.bind('<<NotebookTabChanged>>', lambda e: self._tb_generar(True))
    self._tb_generar(True)


def bind_tableros_methods(cls):
    cls._tb_rango_parse = _tb_rango_parse
    cls._tb_facturas_norm = _tb_facturas_norm
    cls._tb_cfg_tree = _tb_cfg_tree
    cls._tb_set_export = _tb_set_export
    cls._tb_render_comercial = _tb_render_comercial
    cls._tb_render_compras = _tb_render_compras
    cls._tb_render_finanzas = _tb_render_finanzas
    cls._tb_render_stock = _tb_render_stock
    cls._tb_generar = _tb_generar
    cls._tb_export_excel = _tb_export_excel
    cls._tb_export_pdf = _tb_export_pdf
    cls._tb_export_json = _tb_export_json
    cls._fac_ver_tableros_internos = _fac_ver_tableros_internos
