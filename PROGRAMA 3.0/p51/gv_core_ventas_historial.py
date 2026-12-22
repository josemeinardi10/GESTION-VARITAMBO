# -*- coding: utf-8 -*-
"""PASO 54 - HISTORIAL DE VENTAS (solapa dentro de Ventas).

Es una VISTA de solo lectura sobre lo que el programa ya guarda: no crea tablas ni registros nuevos.

* Facturas emitidas desde Ventas (botón FACTURAR): se reconocen por la marca ``origen_ventas`` y, para las emitidas
  antes de que existiera la marca, por los archivos de la carpeta VENTAS_FACTURAR_PENDIENTES.
* Ventas registradas con FINALIZAR VENTA (a un cliente o de contado sin cliente): ítems del Resumen de Cuenta con
  ``origen == 'VENTAS'``.
* Pagos: recibos del cliente (o de la cuenta CONSUMIDOR FINAL) vinculados a cada venta.

Las facturas hechas desde la pestaña Facturación NO se incluyen: este historial es de lo que se vende desde Ventas.
"""
from __future__ import annotations

import copy
import json
import os
from datetime import date, datetime, timedelta
from typing import Any

from gv_core_config import BASE_DIR
from gv_core_utils import abrir_pdf, fmt_money_es, imprimir_pdf, solo_digitos
import gv_core_services as _svc
import gv_core_ventas_facturar as _vf

TIPOS = ('Todos', 'Factura A', 'Factura B', 'Venta sin factura', 'Venta contado')
ESTADOS = ('Todos', _vf.ESTADO_PENDIENTE, _vf.ESTADO_PARCIAL, _vf.ESTADO_CANCELADA)
MEDIOS = ('Todos', 'Efectivo', 'Transferencia', 'Cheque', 'ECHEQ', 'Sin pago')
PERIODOS = ('Hoy', 'Esta semana', 'Este mes', 'Mes anterior', 'Últimos 30 días', 'Este año', 'Todo', 'Personalizado')
ESTADO_SIN_DATO = '—'


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def _r2(v: Any) -> float:
    try:
        return round(float(v or 0.0), 2)
    except Exception:
        return 0.0


def parsear_fecha(txt: Any) -> date | None:
    t = str(txt or '').strip()
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%y'):
        try:
            return datetime.strptime(t[:10] if fmt.startswith('%Y') else t, fmt).date()
        except Exception:
            continue
    return None


def rango_periodo(nombre: str, hoy: date | None = None) -> tuple[date | None, date | None]:
    """(desde, hasta) del período elegido; (None, None) = sin límite."""
    hoy = hoy or date.today()
    n = str(nombre or '').strip()
    if n == 'Hoy':
        return hoy, hoy
    if n == 'Esta semana':
        return hoy - timedelta(days=hoy.weekday()), hoy
    if n == 'Este mes':
        return hoy.replace(day=1), hoy
    if n == 'Mes anterior':
        fin = hoy.replace(day=1) - timedelta(days=1)
        return fin.replace(day=1), fin
    if n == 'Últimos 30 días':
        return hoy - timedelta(days=29), hoy
    if n == 'Este año':
        return hoy.replace(month=1, day=1), hoy
    return None, None


# ----------------------------------------------------------------------------
# Lectura de lo guardado
# ----------------------------------------------------------------------------
def _mapa_nombres(app: Any) -> dict[str, str]:
    nombres = {_vf.CF_KEY: 'CONSUMIDOR FINAL'}
    for c in list(getattr(app, 'clientes', []) or []):
        if not isinstance(c, dict):
            continue
        try:
            key = str(app._cli_key_for_record(c) or '').strip()
        except Exception:
            key = solo_digitos(c.get('cuit', '')) or str(c.get('_uid') or '')
        if key and key not in nombres:       # si dos clientes comparten clave, vale el primero (igual que el resto del programa)
            nombres[key] = str(c.get('nombre', '') or key)
    return nombres


def _ids_facturas_de_ventas() -> dict[int, str]:
    """{id de factura: op_id} según los archivos de la carpeta de operaciones de Ventas (cubre facturas viejas sin marca)."""
    out: dict[int, str] = {}
    base = os.path.join(BASE_DIR, _vf.PENDIENTES_DIRNAME)
    try:
        for nombre in os.listdir(base):
            if not (nombre.endswith('.json') or nombre.endswith('.json.completado')):
                continue
            try:
                with open(os.path.join(base, nombre), 'r', encoding='utf-8') as fh:
                    plan = json.load(fh)
                rid = int(plan.get('rec_id', 0) or 0)
                if rid > 0:
                    out[rid] = str(plan.get('op_id', '') or '')
            except Exception:
                continue
    except Exception:
        pass
    return out


def _iter_facturas(app: Any):
    root = getattr(app, 'facturas', {}) or {}
    for rec in list(root.get('consumidor_final', []) or []):
        if isinstance(rec, dict):
            yield 'consumidor_final', rec
    for key, lista in (root.get('clientes', {}) or {}).items():
        for rec in list(lista or []):
            if isinstance(rec, dict):
                yield str(key), rec


def _resumenes(app: Any) -> dict[str, dict]:
    try:
        return dict((getattr(app, 'resumenes', {}) or {}).get('clientes', {}) or {})
    except Exception:
        return {}


def _pendiente(obj: dict, item: dict) -> float:
    from gv_core_ctacte import _res_item_pendiente_monto
    return float(_res_item_pendiente_monto(obj, item) or 0.0)


def _recibos_vinculados(app: Any, key: str, marcas: list[str]) -> list[dict]:
    marcas = [m for m in marcas if m]
    if not marcas:
        return []
    try:
        lista = list((((getattr(app, 'recibos', {}) or {}).get('clientes', {}) or {}).get(key, [])) or [])
    except Exception:
        return []
    out = []
    for r in lista:
        if not isinstance(r, dict):
            continue
        obs = str(r.get('observaciones', '') or '')
        if any(m in obs for m in marcas):
            out.append({
                'numero': r.get('numero'), 'fecha': str(r.get('fecha', '') or ''), 'pdf': str(r.get('pdf_path', '') or ''),
                'monto': _r2(r.get('monto_total', sum(_r2(i.get('monto')) for i in r.get('items', []) or []))),
                'medios': [str(i.get('forma_pago', '') or '') for i in (r.get('items') or []) if isinstance(i, dict)],
                'items': [dict(i) for i in (r.get('items') or []) if isinstance(i, dict)],
            })
    return out


def _medios(recibos: list[dict], pagado: float) -> list[str]:
    m: list[str] = []
    for r in recibos:
        for x in r['medios']:
            if x and x not in m:
                m.append(x)
    if not m and pagado <= 0.004:
        m = ['Sin pago']
    return m


def _estado(total: float, pagado: float) -> str:
    return _vf.estado_pago(total, pagado)


def _linea_factura(it: dict) -> dict:
    q = float(it.get('qty', 1) or 1)
    u = float(it.get('unit', 0) or 0)
    pct = float(it.get('iva_pct', 0) or 0)
    neto = round(q * u, 2)
    return {'codigo': str(it.get('codigo', '') or ''), 'desc': str(it.get('desc', '') or ''), 'qty': q, 'unit': u,
            'iva_pct': pct, 'importe': round(neto + round(neto * pct / 100.0, 2), 2)}


def _fila_factura(app: Any, rec: dict, op: str, nombres: dict[str, str]) -> dict:
    rid = int(rec.get('id', 0) or 0)
    cae = str(rec.get('cae', '') or '').strip()
    label = _vf.etiqueta_factura(rec)
    total = _r2(rec.get('total'))
    hallado = None
    for key, obj in _resumenes(app).items():
        for it in list((obj or {}).get('items', []) or []):
            try:
                if int(it.get('origen_factura_id', 0) or 0) != rid:
                    continue
            except Exception:
                continue
            cae_it = str(it.get('cae', '') or '').strip()
            if cae and cae_it and cae != cae_it:
                continue
            hallado = (key, obj, it)
            break
        if hallado:
            break
    if hallado:
        key, obj, it = hallado
        saldo = _r2(max(0.0, _pendiente(obj, it)))
        pagado = _r2(max(0.0, total - saldo))
        estado = _estado(total, pagado)
        op = op or str(it.get('venta_op', '') or '')
        recibos = _recibos_vinculados(app, key, [op, f'Cobro de {label}'])
    else:
        key, saldo, pagado, estado, recibos = '', 0.0, 0.0, ESTADO_SIN_DATO, []
    cliente = str(rec.get('cliente', '') or (rec.get('cliente_snapshot') or {}).get('nombre', '') or nombres.get(key, ''))
    return {
        'origen': 'FACTURA', 'id': rid, 'ref': f'F{rid}', 'op': op, 'fecha': str(rec.get('fecha', '') or ''),
        'fecha_dt': parsear_fecha(rec.get('fecha')), 'cliente': cliente or 'CONSUMIDOR FINAL', 'cliente_key': key,
        'tipo': str(rec.get('tipo', '') or 'Factura'), 'numero': label, 'cae': cae,
        'total': total, 'pagado': pagado, 'saldo': saldo, 'estado': estado, 'medios': _medios(recibos, pagado) if hallado else [],
        'items': [_linea_factura(x) for x in list(rec.get('items') or []) if isinstance(x, dict)],
        'recibos': recibos, 'pdf_factura': str(rec.get('pdf_path', '') or ''), 'pdf_comprobante': '', 'rec': rec,
    }


def _filas_ventas_sin_factura(app: Any, nombres: dict[str, str]) -> list[dict]:
    filas = []
    for key, obj in _resumenes(app).items():
        grupos: dict[str, list[dict]] = {}
        for it in list((obj or {}).get('items', []) or []):
            if it.get('origen') != 'VENTAS' or it.get('auto_factura') or not it.get('venta_ref'):
                continue
            grupos.setdefault(str(it['venta_ref']), []).append(it)
        for ref, its in grupos.items():
            total = _r2(sum(_svc._recibo_item_total_bruto(obj, it) for it in its))
            pagado = _r2(sum(_svc._recibo_item_pagado_monto(it) for it in its))
            saldo = _r2(max(0.0, total - pagado))
            nombre = nombres.get(key, key)
            contado = key == _vf.CF_KEY or nombre.strip().upper() == 'CONSUMIDOR FINAL'
            recibos = _recibos_vinculados(app, key, [f'Cobro de {ref}'])
            lineas = []
            for it in its:
                desc = str(it.get('desc', '') or '')
                if not desc:
                    orden = str(it.get('orden', '') or '')
                    desc = orden.split('|', 1)[1].strip() if '|' in orden else orden
                q = it.get('qty')
                lineas.append({'codigo': str(it.get('codigo', '') or ''), 'desc': desc, 'qty': float(q) if q not in (None, '') else None,
                               'unit': float(it['unit']) if it.get('unit') not in (None, '') else None,
                               'iva_pct': float(it.get('iva_pct', 0) or 0), 'importe': _r2(_svc._recibo_item_total_bruto(obj, it)),
                               'iva_modificado': bool(it.get('iva_modificado'))})
            filas.append({
                'origen': 'VENTA', 'id': ref, 'ref': ref, 'op': ref, 'fecha': str(its[0].get('fecha', '') or ''),
                'fecha_dt': parsear_fecha(its[0].get('fecha')), 'cliente': nombre,
                'cliente_key': key, 'tipo': 'Venta contado' if contado else 'Venta sin factura', 'numero': ref, 'cae': '',
                'total': total, 'pagado': pagado, 'saldo': saldo, 'estado': _estado(total, pagado),
                'medios': _medios(recibos, pagado), 'items': lineas, 'recibos': recibos, 'pdf_factura': '',
                'pdf_comprobante': next((str(i.get('comprobante_pdf')) for i in its if i.get('comprobante_pdf')), ''), 'rec': None,
            })
    return filas


def reunir_ventas(app: Any) -> list[dict]:
    """Todas las ventas hechas desde la pestaña Ventas, de la más nueva a la más vieja."""
    nombres = _mapa_nombres(app)
    respaldo = _ids_facturas_de_ventas()
    filas: list[dict] = []
    vistos: set[int] = set()
    for _bucket, rec in _iter_facturas(app):
        try:
            rid = int(rec.get('id', 0) or 0)
        except Exception:
            continue
        op = str(rec.get('origen_ventas') or '')
        if not op and rid not in respaldo:
            continue
        if rid in vistos:
            continue
        vistos.add(rid)
        filas.append(_fila_factura(app, rec, op or respaldo.get(rid, ''), nombres))
    filas.extend(_filas_ventas_sin_factura(app, nombres))
    filas.sort(key=lambda f: (f['fecha_dt'] or date.min, str(f['numero'])), reverse=True)
    return filas


# ----------------------------------------------------------------------------
# Filtros, totales y exportación
# ----------------------------------------------------------------------------
def filtrar_ventas(filas: list[dict], *, desde: date | None = None, hasta: date | None = None, cliente: str = '',
                   producto: str = '', tipo: str = 'Todos', estado: str = 'Todos', medio: str = 'Todos',
                   texto: str = '') -> list[dict]:
    cliente, producto, texto = cliente.strip().casefold(), producto.strip().casefold(), texto.strip().casefold()
    out = []
    for f in filas:
        d = f.get('fecha_dt')
        if (desde or hasta) and d is None:
            continue
        if desde and d < desde:
            continue
        if hasta and d > hasta:
            continue
        if cliente and cliente not in str(f['cliente']).casefold():
            continue
        if producto and not any(producto in (str(l.get('desc', '')) + ' ' + str(l.get('codigo', ''))).casefold() for l in f['items']):
            continue
        if tipo not in ('', 'Todos') and f['tipo'] != tipo:
            continue
        if estado not in ('', 'Todos') and f['estado'] != estado:
            continue
        if medio not in ('', 'Todos') and medio not in f['medios']:
            continue
        if texto:
            pajar = ' '.join([str(f['cliente']), str(f['numero']), str(f['tipo']), ' '.join(f['medios']),
                              ' '.join(f"{l.get('codigo', '')} {l.get('desc', '')}" for l in f['items'])]).casefold()
            if texto not in pajar:
                continue
        out.append(f)
    return out


def totales_ventas(filas: list[dict]) -> dict:
    n = len(filas)
    vendido = _r2(sum(f['total'] for f in filas))
    return {'cantidad': n, 'vendido': vendido, 'cobrado': _r2(sum(f['pagado'] for f in filas)),
            'pendiente': _r2(sum(f['saldo'] for f in filas)), 'ticket': _r2(vendido / n) if n else 0.0}


def exportar_excel(filas: list[dict], ruta: str) -> str:
    """Guarda lo que se está viendo en un .xlsx (hoja Ventas + hoja Detalle)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = 'Ventas'
    cab = ['Fecha', 'Cliente', 'Tipo', 'Número', 'Total', 'Pagado', 'Saldo', 'Estado', 'Medios de pago', 'CAE']
    ws.append(cab)
    for f in filas:
        ws.append([f['fecha'], f['cliente'], f['tipo'], f['numero'], f['total'], f['pagado'], f['saldo'], f['estado'],
                   ', '.join(f['medios']), f.get('cae', '')])
    t = totales_ventas(filas)
    ws.append([])
    ws.append(['TOTALES', f"{t['cantidad']} ventas", '', '', t['vendido'], t['cobrado'], t['pendiente'], '', f"Ticket promedio: {t['ticket']}"])
    det = wb.create_sheet('Detalle')
    det.append(['Fecha', 'Número', 'Cliente', 'Código', 'Descripción', 'Cantidad', 'Precio s/IVA', 'IVA %', 'Importe c/IVA'])
    for f in filas:
        for l in f['items']:
            det.append([f['fecha'], f['numero'], f['cliente'], l.get('codigo', ''), l.get('desc', ''), l.get('qty'),
                        l.get('unit'), l.get('iva_pct'), l.get('importe')])
    relleno = PatternFill('solid', fgColor='DDE6F3')
    for hoja in (ws, det):
        for c in hoja[1]:
            c.font = Font(bold=True)
            c.fill = relleno
        hoja.freeze_panes = 'A2'
        for col in hoja.columns:
            ancho = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            hoja.column_dimensions[col[0].column_letter].width = min(48, ancho + 2)
    for fila in ws.iter_rows(min_row=2):
        for c in fila[4:7]:
            c.number_format = '#,##0.00'
    for fila in det.iter_rows(min_row=2):
        for c in (fila[6], fila[8]):
            c.number_format = '#,##0.00'
    os.makedirs(os.path.dirname(os.path.abspath(ruta)) or '.', exist_ok=True)
    wb.save(ruta)
    return ruta


def texto_detalle(f: dict) -> str:
    lineas = [f"{f['tipo']}  {f['numero']}   |   {f['fecha']}", f"Cliente: {f['cliente']}", '',
              f"Total: $ {fmt_money_es(f['total'])}   Pagado: $ {fmt_money_es(f['pagado'])}   Saldo: $ {fmt_money_es(f['saldo'])}   ({f['estado']})"]
    if f['medios']:
        lineas.append('Medios de pago: ' + ', '.join(f['medios']))
    if f.get('cae'):
        lineas.append(f"CAE: {f['cae']}")
    return '\n'.join(lineas)


# ----------------------------------------------------------------------------
# Interfaz
# ----------------------------------------------------------------------------
def _pdf_de_factura(app: Any, f: dict) -> str:
    rec = f.get('rec')
    if not rec:
        return ''
    try:
        return str(app._fac_ensure_pdf_for_record(rec, force_regen=False) or '')
    except Exception:
        return str(f.get('pdf_factura', '') or '')


def _abrir(path: str, parent: Any, messagebox: Any, imprimir: bool = False) -> None:
    if not path or not os.path.exists(path):
        messagebox.showwarning('Historial', 'No se encontró el archivo PDF. Puede haberse movido o borrado.', parent=parent)
        return
    try:
        if imprimir:
            if not imprimir_pdf(path):
                messagebox.showwarning('Imprimir', f'No se pudo imprimir automáticamente.\nEl PDF está en:\n{path}', parent=parent)
        else:
            abrir_pdf(path)
    except Exception as exc:
        messagebox.showwarning('Historial', f'No se pudo abrir el archivo: {exc}', parent=parent)


def crear_panel_historial(app: Any, parent: Any, sub_nb: Any) -> None:
    """Arma el panel dentro de la solapa 'Historial de ventas'. Los datos se leen recién al abrir la solapa."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from gv_core_ventas_facturar import _centrar_ventana

    bg = '#f2f4f7'
    est = {'todas': [], 'filtradas': [], 'sucio': True}
    v = {k: tk.StringVar(value=val) for k, val in
         [('per', 'Este mes'), ('desde', ''), ('hasta', ''), ('cli', ''), ('prod', ''), ('tipo', 'Todos'),
          ('estado', 'Todos'), ('medio', 'Todos'), ('texto', '')]}
    totales_var = tk.StringVar(value='')

    # ---------------- filtros ----------------
    fr = tk.LabelFrame(parent, text='  🔎  FILTROS  ', bg='#ffffff', fg='#0b3d91', font=('Segoe UI', 10, 'bold'),
                       padx=10, pady=6, bd=2, relief='groove')
    fr.pack(fill='x', padx=10, pady=(8, 4))

    def campo(fila: int, col: int, texto: str, widget: Any) -> None:
        tk.Label(fr, text=texto, bg='#ffffff', font=('Segoe UI', 9, 'bold')).grid(row=fila * 2, column=col, sticky='w', padx=4)
        widget.grid(row=fila * 2 + 1, column=col, sticky='we', padx=4, pady=(0, 4))

    cb_per = ttk.Combobox(fr, textvariable=v['per'], values=list(PERIODOS), state='readonly', width=15)
    e_desde = ttk.Entry(fr, textvariable=v['desde'], width=12)
    e_hasta = ttk.Entry(fr, textvariable=v['hasta'], width=12)
    campo(0, 0, 'Período', cb_per)
    campo(0, 1, 'Desde (DD/MM/AAAA)', e_desde)
    campo(0, 2, 'Hasta (DD/MM/AAAA)', e_hasta)
    campo(0, 3, 'Cliente', ttk.Entry(fr, textvariable=v['cli'], width=22))
    campo(0, 4, 'Producto (código o nombre)', ttk.Entry(fr, textvariable=v['prod'], width=24))
    campo(1, 0, 'Tipo', ttk.Combobox(fr, textvariable=v['tipo'], values=list(TIPOS), state='readonly', width=17))
    campo(1, 1, 'Estado de pago', ttk.Combobox(fr, textvariable=v['estado'], values=list(ESTADOS), state='readonly', width=20))
    campo(1, 2, 'Medio de pago', ttk.Combobox(fr, textvariable=v['medio'], values=list(MEDIOS), state='readonly', width=13))
    campo(1, 3, 'Buscar texto', ttk.Entry(fr, textvariable=v['texto'], width=22))
    botones_f = tk.Frame(fr, bg='#ffffff')
    botones_f.grid(row=3, column=4, sticky='e', padx=4)
    ttk.Button(botones_f, text='Limpiar filtros', command=lambda: limpiar()).pack(side='left', padx=(0, 6))
    ttk.Button(botones_f, text='⟳ Actualizar', command=lambda: recargar()).pack(side='left')

    # ---------------- totales ----------------
    tk.Label(parent, textvariable=totales_var, bg='#e8f0fb', fg='#0f2a52', font=('Segoe UI', 12, 'bold'), anchor='w',
             padx=12, pady=6).pack(fill='x', padx=10, pady=4)

    # ---------------- tabla ----------------
    marco = tk.Frame(parent, bg=bg)
    marco.pack(fill='both', expand=True, padx=10, pady=4)
    cols = ('fecha', 'cliente', 'tipo', 'numero', 'total', 'pagado', 'saldo', 'estado', 'medios')
    tree = ttk.Treeview(marco, columns=cols, show='headings', height=12, selectmode='browse')
    for c, t, w, a in [('fecha', 'FECHA', 85, 'center'), ('cliente', 'CLIENTE', 200, 'w'), ('tipo', 'TIPO', 120, 'w'),
                       ('numero', 'N° / REF.', 150, 'w'), ('total', 'TOTAL', 105, 'e'), ('pagado', 'PAGADO', 105, 'e'),
                       ('saldo', 'SALDO', 105, 'e'), ('estado', 'ESTADO', 140, 'center'), ('medios', 'MEDIOS DE PAGO', 170, 'w')]:
        tree.heading(c, text=t)
        tree.column(c, width=w, anchor=a)
    tree.tag_configure('pend', foreground='#b45309')
    tree.tag_configure('parc', foreground='#1d4ed8')
    tree.tag_configure('canc', foreground='#166534')
    sby = ttk.Scrollbar(marco, orient='vertical', command=tree.yview)
    tree.configure(yscrollcommand=sby.set)
    tree.pack(side='left', fill='both', expand=True)
    sby.pack(side='right', fill='y')

    # ---------------- acciones ----------------
    barra = tk.Frame(parent, bg=bg)
    barra.pack(fill='x', padx=10, pady=(2, 8))

    def seleccionada() -> dict | None:
        try:
            sel = tree.selection()
            return est['filtradas'][int(sel[0])] if sel else None
        except Exception:
            return None

    def requerir() -> dict | None:
        f = seleccionada()
        if f is None:
            messagebox.showinfo('Historial', 'Seleccioná primero una venta de la lista.', parent=app)
        return f

    def ver_detalle(_e: Any = None) -> None:
        f = requerir()
        if f is not None:
            _ventana_detalle(app, f, tk, ttk, messagebox)

    def doc_principal(f: dict) -> str:
        return _pdf_de_factura(app, f) if f['origen'] == 'FACTURA' else str(f.get('pdf_comprobante', '') or '')

    def abrir_doc(imprimir: bool = False) -> None:
        f = requerir()
        if f is None:
            return
        ruta = doc_principal(f)
        if not ruta:
            messagebox.showinfo('Historial', 'Esta venta no tiene un comprobante en PDF (se registró sin factura y sin comprobante impreso).', parent=app)
            return
        _abrir(ruta, app, messagebox, imprimir)

    def abrir_recibo(imprimir: bool = False) -> None:
        f = requerir()
        if f is None:
            return
        pdfs = [r for r in f['recibos'] if r.get('pdf')]
        if not pdfs:
            messagebox.showinfo('Historial', 'Esta venta no tiene recibo (no hubo pagos).', parent=app)
            return
        _abrir(pdfs[-1]['pdf'], app, messagebox, imprimir)

    def exportar() -> None:
        if not est['filtradas']:
            messagebox.showinfo('Historial', 'No hay ventas para exportar con estos filtros.', parent=app)
            return
        ruta = filedialog.asksaveasfilename(parent=app, title='Exportar historial de ventas', defaultextension='.xlsx',
                                            initialfile=f"Historial_ventas_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                                            filetypes=[('Excel', '*.xlsx')])
        if not ruta:
            return
        try:
            exportar_excel(est['filtradas'], ruta)
            messagebox.showinfo('Historial', f'Se exportaron {len(est["filtradas"])} ventas a:\n{ruta}', parent=app)
        except Exception as exc:
            messagebox.showerror('Historial', f'No se pudo exportar: {exc}', parent=app)

    for texto, cmd in [('🔍 Ver detalle', ver_detalle), ('📄 Abrir factura / comprobante', lambda: abrir_doc(False)),
                       ('🧾 Abrir recibo', lambda: abrir_recibo(False)), ('🖨 Imprimir factura / comprobante', lambda: abrir_doc(True)),
                       ('🖨 Imprimir recibo', lambda: abrir_recibo(True)), ('📊 Exportar a Excel', exportar)]:
        tk.Button(barra, text=texto, command=cmd, font=('Segoe UI', 9, 'bold'), padx=8, pady=4).pack(side='left', padx=(0, 6))
    tree.bind('<Double-Button-1>', ver_detalle)

    # ---------------- lógica ----------------
    def rango() -> tuple[date | None, date | None]:
        if v['per'].get() == 'Personalizado':
            return parsear_fecha(v['desde'].get()), parsear_fecha(v['hasta'].get())
        return rango_periodo(v['per'].get())

    def aplicar(*_: Any) -> None:
        personalizado = v['per'].get() == 'Personalizado'
        for e in (e_desde, e_hasta):
            try:
                e.configure(state='normal' if personalizado else 'disabled')
            except Exception:
                pass
        desde, hasta = rango()
        est['filtradas'] = filtrar_ventas(est['todas'], desde=desde, hasta=hasta, cliente=v['cli'].get(), producto=v['prod'].get(),
                                          tipo=v['tipo'].get(), estado=v['estado'].get(), medio=v['medio'].get(), texto=v['texto'].get())
        try:
            tree.delete(*tree.get_children())
        except Exception:
            pass
        for i, f in enumerate(est['filtradas']):
            tag = {_vf.ESTADO_PENDIENTE: 'pend', _vf.ESTADO_PARCIAL: 'parc', _vf.ESTADO_CANCELADA: 'canc'}.get(f['estado'], '')
            tree.insert('', 'end', iid=str(i), tags=(tag,) if tag else (), values=(
                f['fecha'], f['cliente'], f['tipo'], f['numero'], fmt_money_es(f['total']), fmt_money_es(f['pagado']),
                fmt_money_es(f['saldo']), f['estado'], ', '.join(f['medios'])))
        t = totales_ventas(est['filtradas'])
        totales_var.set(f"Ventas: {t['cantidad']}     Vendido: $ {fmt_money_es(t['vendido'])}     Cobrado: $ {fmt_money_es(t['cobrado'])}"
                        f"     Pendiente: $ {fmt_money_es(t['pendiente'])}     Ticket promedio: $ {fmt_money_es(t['ticket'])}")

    def recargar() -> None:
        try:
            est['todas'] = reunir_ventas(app)
        except Exception as exc:
            est['todas'] = []
            messagebox.showerror('Historial', f'No se pudo leer el historial: {exc}', parent=app)
        est['sucio'] = False
        aplicar()

    def limpiar() -> None:
        for k, val in [('per', 'Este mes'), ('desde', ''), ('hasta', ''), ('cli', ''), ('prod', ''), ('tipo', 'Todos'),
                       ('estado', 'Todos'), ('medio', 'Todos'), ('texto', '')]:
            v[k].set(val)
        aplicar()

    def visible() -> bool:
        try:
            return str(sub_nb.select()) == str(parent)
        except Exception:
            return False

    def al_cambiar_solapa(_e: Any = None) -> None:
        if visible() and est['sucio']:
            recargar()

    def invalidar() -> None:
        est['sucio'] = True
        if visible():
            recargar()

    for k in v:
        v[k].trace_add('write', aplicar)
    sub_nb.bind('<<NotebookTabChanged>>', al_cambiar_solapa, add='+')
    app._gv52_hist_invalidar = invalidar
    app._gv52_hist_recargar = recargar
    aplicar()


def _ventana_detalle(app: Any, f: dict, tk: Any, ttk: Any, messagebox: Any) -> None:
    from gv_core_ventas_facturar import _centrar_ventana
    win = tk.Toplevel(app)
    win.title(f"Detalle de la venta - {f['numero']}")
    win.transient(app)
    box = ttk.Frame(win, padding=12)
    box.pack(fill='both', expand=True)
    tk.Label(box, text=texto_detalle(f), justify='left', anchor='w', font=('Segoe UI', 10, 'bold')).pack(fill='x')
    cols = ('codigo', 'desc', 'qty', 'unit', 'iva', 'importe')
    tv = ttk.Treeview(box, columns=cols, show='headings', height=min(10, max(3, len(f['items']))))
    for c, t, w, a in [('codigo', 'CÓDIGO', 90, 'w'), ('desc', 'DESCRIPCIÓN', 300, 'w'), ('qty', 'CANT.', 60, 'e'),
                       ('unit', 'P. UNIT. S/IVA', 110, 'e'), ('iva', 'IVA %', 60, 'e'), ('importe', 'IMPORTE C/IVA', 120, 'e')]:
        tv.heading(c, text=t)
        tv.column(c, width=w, anchor=a)
    for l in f['items']:
        tv.insert('', 'end', values=(l.get('codigo', ''), l.get('desc', ''), '' if l.get('qty') is None else f"{l['qty']:g}",
                                     '' if l.get('unit') is None else fmt_money_es(l['unit']),
                                     _vf.texto_pct(l.get('iva_pct', 0)) + (' ✎' if l.get('iva_modificado') else ''),
                                     fmt_money_es(l.get('importe', 0))))
    tv.pack(fill='both', expand=True, pady=8)
    if f['recibos']:
        tk.Label(box, text='Pagos / recibos', font=('Segoe UI', 10, 'bold'), anchor='w').pack(fill='x')
        for r in f['recibos']:
            detalle = ' | '.join(f"{i.get('forma_pago', '')}: $ {fmt_money_es(i.get('monto', 0))}" for i in r['items'])
            tk.Label(box, text=f"Recibo N° {r['numero']}  ({r['fecha']}):  {detalle}", anchor='w', justify='left').pack(fill='x')
    ttk.Button(box, text='Cerrar', command=win.destroy).pack(anchor='e', pady=(10, 0))
    _centrar_ventana(win)
