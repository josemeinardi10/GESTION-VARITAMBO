# -*- coding: utf-8 -*-
"""PASO 51 - Integración inicial de lector USB de códigos de barras en Ventas.

Los lectores USB HID escriben el código como teclado y suelen finalizar con Enter.
Este módulo recibe esa entrada en un Entry dedicado y reutiliza el cálculo de
precio/IVA de la lista de precios; no altera facturación, stock ni persistencia.
"""
from __future__ import annotations
from typing import Any, Callable

try:
    import tkinter as tk
    from tkinter import messagebox
except Exception:  # pragma: no cover
    tk = None
    messagebox = None

VERSION_PASO = 'PASO51_LECTOR_CODIGOS_BARRAS_VENTAS'


def _norm(value: Any) -> str:
    return ''.join(str(value or '').strip().split()).casefold()


def _buscar_fila(app: Any, codigo: str) -> tuple[dict | None, str]:
    """Busca código exacto en filas de listas o barcode del catálogo de productos."""
    listas = list(getattr(app, 'listas', []) or [])
    objetivo = _norm(codigo)
    matches: list[dict] = []

    # Primero: el código leído puede ser directamente el código de la lista.
    for li, lista in enumerate(listas):
        for ri, row in enumerate(list((lista or {}).get('rows', []) or [])):
            if not isinstance(row, dict):
                continue
            if _norm(row.get('codigo', '')) == objetivo:
                matches.append({'list_idx': li, 'row_idx': ri, 'codigo': row.get('codigo', ''),
                                'descripcion': row.get('descripcion', '')})

    # Segundo: vincula barcode del catálogo con el código interno/código de lista.
    root = getattr(app, 'productos', None)
    products = root.get('items', []) if isinstance(root, dict) else []
    for prod in products or []:
        if not isinstance(prod, dict):
            continue
        barcodes = [prod.get('codigo_barras', '')]
        extra = prod.get('codigos_barras', prod.get('codigos_barra', []))
        if isinstance(extra, str):
            barcodes.append(extra)
        elif isinstance(extra, (list, tuple, set)):
            barcodes.extend(extra)
        if not any(_norm(x) == objetivo for x in barcodes if x):
            continue
        codigos_producto = {_norm(prod.get('codigo_interno', '')), _norm(prod.get('codigo', ''))}
        codigos_producto.discard('')
        for li, lista in enumerate(listas):
            for ri, row in enumerate(list((lista or {}).get('rows', []) or [])):
                if not isinstance(row, dict) or _norm(row.get('codigo', '')) not in codigos_producto:
                    continue
                matches.append({'list_idx': li, 'row_idx': ri, 'codigo': row.get('codigo', ''),
                                'descripcion': row.get('descripcion', '')})

    # Deduplica misma fila encontrada por ambas rutas.
    unique = {(m['list_idx'], m['row_idx']): m for m in matches}
    matches = list(unique.values())
    if not matches:
        return None, 'No encontré ese código en las listas de precios ni en los códigos de barras vinculados a productos.'
    if len(matches) > 1:
        # Un mismo código en más de una lista puede tener precios diferentes.
        # No elegir silenciosamente una lista incorrecta.
        return None, 'El código aparece en más de una lista de precios. Para evitar cobrar un precio incorrecto, elegí el artículo desde el buscador de listas.'
    return matches[0], ''


def _agregar_por_codigo(app: Any, calcular_item: Callable, codigo: str) -> tuple[bool, str]:
    info, error = _buscar_fila(app, codigo)
    if error or not info:
        return False, error
    item, error = calcular_item(app, info)
    if error or not item:
        return False, error or 'No se pudo calcular el precio del artículo.'

    carrito = getattr(app, 'ventas_items', None)
    if not isinstance(carrito, list):
        carrito = []
        app.ventas_items = carrito

    # Si ya existe el mismo artículo con misma lista/precio/IVA, aumenta cantidad.
    for actual in carrito:
        if (str(actual.get('codigo', '')).strip().casefold() == str(item.get('codigo', '')).strip().casefold()
                and str(actual.get('desc', '')).strip().casefold() == str(item.get('desc', '')).strip().casefold()
                and actual.get('lista_idx') == item.get('lista_idx')
                and float(actual.get('unit', 0) or 0) == float(item.get('unit', 0) or 0)
                and float(actual.get('iva_pct', 0) or 0) == float(item.get('iva_pct', 0) or 0)):
            actual['qty'] = float(actual.get('qty', 1) or 1) + 1
            app._gv_ventas_refresh()
            return True, f"Cantidad actualizada: {item.get('desc', '')}"

    item['qty'] = 1.0
    carrito.append(dict(item))
    app._gv_ventas_refresh()
    return True, f"Agregado: {item.get('desc', '')}"


def _procesar(app: Any, calcular_item: Callable) -> str:
    entry = getattr(app, '_gv51_barcode_entry', None)
    if entry is None:
        return 'break'
    codigo = str(entry.get() or '').strip()
    try:
        entry.delete(0, 'end')
    except Exception:
        pass
    if not codigo:
        return 'break'
    ok, mensaje = _agregar_por_codigo(app, calcular_item, codigo)
    if not ok:
        try:
            messagebox.showwarning('Lector de códigos de barras', f'{mensaje}\n\nCódigo leído: {codigo}', parent=app)
        except Exception:
            pass
    try:
        entry.focus_set()
    except Exception:
        pass
    return 'break'


def _crear_fila_lector(app: Any, parent: Any, calcular_item: Callable) -> None:
    fila = tk.LabelFrame(parent, text='  LECTOR DE CÓDIGOS DE BARRAS  ', bg='#ffffff', fg='#075985',
                         font=('Segoe UI', 10, 'bold'), padx=10, pady=5, bd=2, relief='groove')
    fila.pack(fill='x', padx=12, pady=(5, 4), before=parent.winfo_children()[1] if len(parent.winfo_children()) > 1 else None)
    tk.Label(fila, text='Escaneá un producto:', bg='white', font=('Segoe UI', 10, 'bold')).pack(side='left')
    entry = tk.Entry(fila, font=('Consolas', 14), relief='solid', bd=1, width=28)
    entry.pack(side='left', fill='x', expand=True, padx=10, ipady=3)
    app._gv51_barcode_entry = entry
    tk.Label(fila, text='USB: el lector debe enviar Enter al terminar', bg='white', fg='#64748b',
             font=('Segoe UI', 8)).pack(side='right')
    entry.bind('<Return>', lambda _e: _procesar(app, calcular_item))
    entry.bind('<KP_Enter>', lambda _e: _procesar(app, calcular_item))
    # Recupera el foco al terminar el armado de la pestaña, sin forzarlo mientras
    # el usuario está editando cantidades, cliente u otros controles.
    try:
        app.after(350, entry.focus_set)
    except Exception:
        pass


def bind_ventas_barcode_methods(cls: Any, calcular_item: Callable) -> None:
    original = getattr(cls, '_gv_ventas_crear_tab', None)
    if not callable(original) or getattr(original, '_gv51_barcode_wrapped', False):
        return

    def crear_tab_con_lector(self: Any) -> None:
        original(self)
        try:
            nueva = self.ventas_subnotebook.nametowidget(self.ventas_subnotebook.tabs()[0])
            _crear_fila_lector(self, nueva, calcular_item)
        except Exception as exc:
            try:
                from gv_core_logs import log_event
                log_event('VENTAS_BARCODE', 'No se pudo crear el campo del lector', detalle=str(exc), level='ERROR')
            except Exception:
                pass

    crear_tab_con_lector._gv51_barcode_wrapped = True  # type: ignore[attr-defined]
    cls._gv_ventas_crear_tab = crear_tab_con_lector
