# -*- coding: utf-8 -*-
"""Pruebas del PASO 54: IVA modificable por venta + Historial de ventas.

Usa la lógica real del programa (facturas, resúmenes de cuenta, recibos, caja) sobre un laboratorio JSON temporal;
ARCA y la impresión se simulan. Uso:  python ejecutar_pruebas_historial_iva.py
"""
from __future__ import annotations

import copy
import os
import sys
import traceback
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import gv_core_ventas_facturar as vf  # noqa: E402
import gv_core_ventas_historial as vh  # noqa: E402
import ejecutar_pruebas_ventas_facturar as t  # noqa: E402
from gv_core_ctacte import _calc_resumen as _ct_calc_resumen  # noqa: E402

RES = []


def caso(nombre):
    def deco(fn):
        try:
            fn()
            RES.append((nombre, True, ''))
        except Exception as exc:
            RES.append((nombre, False, f'{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}'))
        return fn
    return deco


class AppH(t.AppPrueba):
    _calc_resumen = _ct_calc_resumen


def nueva():
    t._bind_app_class()
    backend, tmp, _ = t._build_local_backend()
    app = AppH(backend, tmp)
    t._seed_lab_data(app)
    app.clientes = t.nueva_app()[0].clientes          # (esto reasigna vf.BASE_DIR, por eso va antes)
    vf.BASE_DIR = tmp
    vh.BASE_DIR = tmp
    return app


def it(desc='Art', qty=1.0, unit=100.0, pct=21.0, cod='A1'):
    d = t.item(desc=desc, qty=qty, unit=unit, pct=pct, cod=cod)
    return d


# ===================================================================== IVA
@caso('IVA de la venta: se aplica a todos, el precio sin IVA NO cambia y "Según lista" lo devuelve')
def _():
    items = [it(unit=100, pct=21.0), it(desc='B', qty=2, unit=50, pct=21.0, cod='B')]
    vf.aplicar_iva_venta(items, '10,5%')
    assert all(i['iva_pct'] == 10.5 and i['iva_pct_lista'] == 21.0 and i['iva_origen'] == 'venta' for i in items)
    sub, iva, total = vf.totales_carrito(items)
    assert (sub, iva, total) == (200.0, 21.0, 221.0)            # neto igual (200), IVA 10,5 %
    assert vf.hay_iva_modificado(items) and '10,5%' in vf.descripcion_iva_modificado(items)
    vf.aplicar_iva_venta(items, 'Según lista')
    assert [i['iva_pct'] for i in items] == [21.0, 21.0] and vf.totales_carrito(items)[2] == 242.0
    assert not vf.hay_iva_modificado(items) and vf.descripcion_iva_modificado(items) == ''


@caso('IVA por artículo: solo ese cambia; un artículo agregado después sigue el IVA de la venta; el manual no se pisa')
def _():
    items = [it(unit=100), it(desc='B', unit=100, cod='B')]
    vf.normalizar_iva_carrito(items, 'Según lista')
    vf.aplicar_iva_venta(items, '10,5%')
    vf.cambiar_iva_item(items[0], 27.0)                                   # a mano, solo este
    items.append(it(desc='C', unit=100, cod='C'))                         # llega nuevo desde Listas con 21 %
    assert vf.normalizar_iva_carrito(items, '10,5%') is True
    assert [i['iva_pct'] for i in items] == [27.0, 10.5, 10.5]
    assert vf.normalizar_iva_carrito(items, '10,5%') is False             # idempotente
    vf.cambiar_iva_item(items[0], None)                                   # "volver al de la lista" queda fijado
    assert items[0]['iva_pct'] == 21.0 and vf.normalizar_iva_carrito(items, '10,5%') is False and items[0]['iva_pct'] == 21.0
    vf.aplicar_iva_venta(items, '0%')                                     # el selector general sí pisa todo, a propósito
    assert [i['iva_pct'] for i in items] == [0.0, 0.0, 0.0]
    assert vf.pct_desde_texto('2,5%') == 2.5 and vf.pct_desde_texto('Según lista') is None and vf.pct_desde_texto('') is None
    assert vf.texto_pct(10.5) == '10,5%' and vf.texto_pct(21) == '21%' and vf.texto_pct(0) == '0%'


@caso('El selector se reinicia solo cuando el carrito queda vacío (la próxima venta no hereda el cambio)')
def _():
    class V:
        v = '10,5%'

        def get(self):
            return self.v

        def set(self, x):
            self.v = x

    class A:
        pass
    a = A()
    a.ventas_iva_modo_var = V()
    a.ventas_items = []
    vf._normalizar_iva_en_app(a)
    assert a.ventas_iva_modo_var.get() == vf.IVA_SEGUN_LISTA
    a.ventas_iva_modo_var.set('10,5%')
    a.ventas_items = [it()]
    vf._normalizar_iva_en_app(a)
    assert a.ventas_items[0]['iva_pct'] == 10.5 and a.ventas_iva_modo_var.get() == '10,5%'


@caso('FACTURAR con IVA modificado: ARCA recibe 10,5 %, el total es el correcto, el resumen y el pago total cancelan')
def _():
    app = nueva()
    items = [it(qty=2, unit=100)]
    vf.aplicar_iva_venta(items, '10,5%')
    res = vf.armar_plan(app, items, 'RI SA')
    assert res['ok'], res
    plan = res['plan']
    assert plan['iva_modificado'] and '10,5%' in plan['iva_aviso']
    assert abs(plan['tot']['total'] - 221.0) < 0.001 and plan['tot']['iva_pct'] == 10.5
    assert '⚠ IVA modificado a mano' in vf.texto_resumen_confirmacion(plan)
    assert not vf.aplicar_pagos_al_plan(plan, [t.pago('Efectivo', 221.0)])
    out = vf.fase_arca(app, plan)
    pay = app.arca_payloads[-1]
    assert out['ok'] and pay['iva_detalle'][0]['pct'] == 10.5 and abs(pay['imp_iva'] - 21.0) < 0.001 and abs(pay['imp_total'] - 221.0) < 0.001
    vf.registrar_resultado_arca(plan, out['resp'])
    r = vf.fase_registro(app, plan)
    assert r['ok'] and r['estado_pago'] == vf.ESTADO_CANCELADA and r['rec']['total'] == 221.0
    assert all('iva_pct_lista' not in x for x in r['rec']['items'])        # el comprobante fiscal no lleva campos internos
    item = t.items_resumen(app, t.CUIT_RI)[0]
    assert item['iva_pct'] == 10.5 and item['paid']


@caso('IVA mezclado (un artículo cambiado a mano): totales por alícuota correctos y factura cancelable')
def _():
    app = nueva()
    items = [it(qty=1, unit=100, cod='A'), it(desc='B', qty=3, unit=33.33, cod='B')]
    vf.normalizar_iva_carrito(items, 'Según lista')
    vf.cambiar_iva_item(items[1], 10.5)
    plan = vf.armar_plan(app, items, 'Mono Juan')['plan']
    pcts = sorted(d['pct'] for d in plan['tot']['detalle'])
    assert pcts == [10.5, 21.0] and '1 de 2' in plan['iva_aviso']
    assert not vf.aplicar_pagos_al_plan(plan, [t.pago('Transferencia', plan['tot']['total'])])
    vf.registrar_resultado_arca(plan, vf.fase_arca(app, plan)['resp'])
    r = vf.fase_registro(app, plan)
    assert r['ok'] and r['estado_pago'] == vf.ESTADO_CANCELADA


@caso('Alícuota no válida para ARCA (18 %) sigue rechazándose aunque venga del cambio manual')
def _():
    app = nueva()
    items = [it()]
    vf.cambiar_iva_item(items[0], 18.0)
    assert not vf.armar_plan(app, items, '')['ok'] and app.arca_calls == 0


@caso('FINALIZAR VENTA con IVA modificado: el resumen guarda 10,5 %, marca el cambio y guarda cantidad y precio para el historial')
def _():
    app = nueva()
    cli = vf.buscar_cliente_exacto(app, 'RI SA')
    items = [it(qty=2, unit=100)]
    vf.aplicar_iva_venta(items, '10,5%')
    sub, iva, total = vf.totales_carrito(items)
    plan = {'tot': {'neto': sub, 'iva': iva, 'total': total}, 'cli_key': t.CUIT_RI, 'pagos': [], 'cli_fiscal': {'nombre': 'RI SA'},
            'iva_aviso': vf.descripcion_iva_modificado(items)}
    assert not vf.aplicar_pagos_al_plan(plan, [t.pago('Efectivo', total)])
    assert '⚠' in vf.texto_confirmacion_venta(plan)
    out = vf.registrar_venta(app, plan, cli, t.CUIT_RI, items)
    row = t.items_resumen(app, t.CUIT_RI)[0]
    assert row['iva_pct'] == 10.5 and row['iva_modificado'] is True and row['qty'] == 2 and row['unit'] == 100.0 and row['paid']
    assert out['recibo']['numero'] and total == 221.0


# ===================================================================== HISTORIAL
def armar_ventas():
    """Siete ventas de distinto tipo + una factura que NO es de Ventas + una vieja sin marca (rescatada por el archivo)."""
    app = nueva()
    S = {}
    _p, S['fac_pend'] = t.facturar(app, [it(desc='Alimento balanceado', qty=2, unit=100, cod='AB1')], 'RI SA', [])
    _p, S['fac_parc'] = t.facturar(app, [it(desc='Vacuna aftosa', qty=1, unit=100, cod='VA2')], 'Mono Juan', [t.pago('Efectivo', 50.0)])
    _p, S['fac_total'] = t.facturar(app, [it(desc='Sal mineral', qty=1, unit=100, cod='SM3')], 'Exento SRL', [t.pago('Transferencia', 121.0)])
    _p, S['fac_cf'] = t.facturar(app, [it(desc='Alimento balanceado', qty=1, unit=100, cod='AB1')], '', [t.pago('Efectivo', 121.0)])
    cli = vf.buscar_cliente_exacto(app, 'RI SA')

    def venta(pagos, cli_, key, items_):
        sub, iva, total = vf.totales_carrito(items_)
        plan = {'tot': {'neto': sub, 'iva': iva, 'total': total}, 'cli_key': key if cli_ else '', 'pagos': [], 'fecha': '01/01/2026',
                'cli_fiscal': {'nombre': 'x'}}
        assert not vf.aplicar_pagos_al_plan(plan, pagos)
        if cli_ is None:
            return plan, vf.registrar_venta_contado(app, plan, items_)
        return plan, vf.registrar_venta(app, plan, cli_, key, items_)
    S['v_pend'] = venta([], cli, t.CUIT_RI, [it(desc='Collar antipulgas', qty=1, unit=100, pct=10.5, cod='CA4')])
    cli2 = vf.buscar_cliente_exacto(app, 'Mono Juan')
    S['v_parc'] = venta([t.pago('Efectivo', 60.0)], cli2, t.CUIT_MONO, [it(desc='Jeringa', qty=2, unit=50, cod='JE5')])
    S['v_cont'] = venta([t.pago('Cheque', 121.0, cheque_numero='5', cheque_banco='Nación', cheque_emision='', cheque_vencimiento='')],
                        None, '', [it(desc='Sal mineral', qty=1, unit=100, cod='SM3')])
    # factura que NO se hizo desde Ventas (como las de la pestaña Facturación): sin marca y sin archivo de operación
    _p, S['ajena'] = t.facturar(app, [it(desc='Factura de Facturación', unit=100, cod='FX')], 'RI SA', [])
    S['ajena']['rec'].pop('origen_ventas', None)
    import json
    base = os.path.join(vf.BASE_DIR, vf.PENDIENTES_DIRNAME)
    for n in os.listdir(base):
        pth = os.path.join(base, n)
        if json.load(open(pth, encoding='utf-8')).get('rec_id') == S['ajena']['rec']['id']:
            os.remove(pth)
    return app, S


@caso('reunir_ventas: incluye lo hecho desde Ventas (7), excluye facturas ajenas, sin duplicados y con estados correctos')
def _():
    app, S = armar_ventas()
    filas = vh.reunir_ventas(app)
    assert len(filas) == 7, [(f['tipo'], f['numero']) for f in filas]
    assert not any(f['origen'] == 'FACTURA' and f['id'] == S['ajena']['rec']['id'] for f in filas)
    assert len({f['ref'] for f in filas}) == 7
    por_num = {f['numero']: f for f in filas}
    f1 = por_num[vf.etiqueta_factura(S['fac_pend']['rec'])]
    assert (f1['tipo'], f1['estado'], f1['total'], f1['pagado'], f1['saldo'], f1['medios']) == ('Factura A', vf.ESTADO_PENDIENTE, 242.0, 0.0, 242.0, ['Sin pago'])
    f2 = por_num[vf.etiqueta_factura(S['fac_parc']['rec'])]
    assert (f2['tipo'], f2['estado'], f2['pagado'], f2['saldo'], f2['medios']) == ('Factura A', vf.ESTADO_PARCIAL, 50.0, 71.0, ['Efectivo'])
    f3 = por_num[vf.etiqueta_factura(S['fac_total']['rec'])]
    assert (f3['tipo'], f3['estado'], f3['saldo'], f3['medios']) == ('Factura B', vf.ESTADO_CANCELADA, 0.0, ['Transferencia'])
    assert f3['recibos'] and f3['recibos'][0]['numero'] and f3['items'][0]['desc'] == 'Sal mineral' and f3['cliente'] == 'Exento SRL'
    f4 = por_num[vf.etiqueta_factura(S['fac_cf']['rec'])]
    assert f4['cliente'] == 'CONSUMIDOR FINAL' and f4['estado'] == vf.ESTADO_CANCELADA and f4['medios'] == ['Efectivo']
    v1 = [f for f in filas if f['tipo'] == 'Venta sin factura']
    assert len(v1) == 2
    pend = next(f for f in v1 if f['cliente'] == 'RI SA')
    assert pend['estado'] == vf.ESTADO_PENDIENTE and abs(pend['total'] - 110.5) < 0.01 and pend['items'][0]['iva_pct'] == 10.5 and pend['medios'] == ['Sin pago']
    parc = next(f for f in v1 if f['cliente'] == 'Mono Juan')
    assert parc['estado'] == vf.ESTADO_PARCIAL and parc['pagado'] == 60.0 and abs(parc['saldo'] - 61.0) < 0.01
    assert parc['items'][0]['qty'] == 2 and parc['items'][0]['desc'] == 'Jeringa' and parc['recibos'][0]['numero']
    cont = next(f for f in filas if f['tipo'] == 'Venta contado')
    assert cont['cliente'] == 'CONSUMIDOR FINAL' and cont['estado'] == vf.ESTADO_CANCELADA and cont['medios'] == ['Cheque']
    assert cont['pdf_comprobante'] and os.path.exists(cont['pdf_comprobante']) and cont['recibos'][0]['pdf']


@caso('Facturas viejas sin marca se rescatan por el archivo de la operación (y no se cuentan dos veces)')
def _():
    app = nueva()
    _p, o = t.facturar(app, [it(desc='Vieja', unit=100)], 'RI SA', [])
    o['rec'].pop('origen_ventas', None)              # como una hecha antes de que existiera la marca
    filas = vh.reunir_ventas(app)
    assert len(filas) == 1 and filas[0]['numero'] == vf.etiqueta_factura(o['rec'])
    assert len(vh.reunir_ventas(app)) == 1


@caso('Filtros: tipo, estado, medio (incluye "Sin pago"), cliente, producto, texto y período')
def _():
    app, S = armar_ventas()
    filas = vh.reunir_ventas(app)
    F = lambda **k: vh.filtrar_ventas(filas, **k)  # noqa: E731
    assert len(F()) == 7
    assert len(F(tipo='Factura A')) == 2 and len(F(tipo='Factura B')) == 2 and len(F(tipo='Venta contado')) == 1
    assert len(F(estado=vf.ESTADO_PENDIENTE)) == 2 and len(F(estado=vf.ESTADO_PARCIAL)) == 2 and len(F(estado=vf.ESTADO_CANCELADA)) == 3
    assert len(F(medio='Sin pago')) == 2 and len(F(medio='Efectivo')) == 3 and len(F(medio='Cheque')) == 1 and len(F(medio='Transferencia')) == 1
    assert {f['cliente'] for f in F(cliente='ri s')} == {'RI SA'} and len(F(cliente='MONO')) == 2
    assert len(F(producto='sal mineral')) == 2 and len(F(producto='AB1')) == 2 and len(F(producto='aftosa')) == 1
    assert len(F(producto='sal', estado=vf.ESTADO_CANCELADA, tipo='Factura B')) == 1
    assert len(F(texto='cheque')) == 1 and len(F(texto='consumidor final')) == 2 and len(F(texto='inexistente')) == 0
    # período: se llevan 2 ventas a una fecha vieja
    viejos = [f for f in filas if f['tipo'] in ('Factura A',)][:1] + [f for f in filas if f['tipo'] == 'Venta contado']
    for f in viejos:
        f['fecha'], f['fecha_dt'] = '15/03/2025', date(2025, 3, 15)
    assert len(vh.filtrar_ventas(filas, desde=date(2025, 3, 1), hasta=date(2025, 3, 31))) == 2
    assert len(vh.filtrar_ventas(filas, desde=date(2025, 4, 1))) == 5
    sin_fecha = dict(filas[0], fecha_dt=None)
    assert vh.filtrar_ventas([sin_fecha], desde=date(2025, 1, 1)) == [] and len(vh.filtrar_ventas([sin_fecha])) == 1


@caso('Totales del historial: cantidad, vendido, cobrado, pendiente y ticket promedio')
def _():
    app, S = armar_ventas()
    filas = vh.reunir_ventas(app)
    tot = vh.totales_ventas(filas)
    assert tot['cantidad'] == 7
    assert abs(tot['vendido'] - (242 + 121 + 121 + 121 + 110.5 + 121 + 121)) < 0.02, tot
    assert abs(tot['cobrado'] + tot['pendiente'] - tot['vendido']) < 0.02
    assert abs(tot['cobrado'] - (50 + 121 + 121 + 60 + 121)) < 0.02 and abs(tot['ticket'] - tot['vendido'] / 7) < 0.01
    assert vh.totales_ventas([]) == {'cantidad': 0, 'vendido': 0.0, 'cobrado': 0.0, 'pendiente': 0.0, 'ticket': 0.0}


@caso('Períodos: Hoy, Esta semana, Este mes, Mes anterior, Últimos 30 días, Este año y Todo')
def _():
    hoy = date(2026, 12, 16)                                  # miércoles
    assert vh.rango_periodo('Hoy', hoy) == (hoy, hoy)
    assert vh.rango_periodo('Esta semana', hoy) == (date(2026, 12, 14), hoy)
    assert vh.rango_periodo('Este mes', hoy) == (date(2026, 12, 1), hoy)
    assert vh.rango_periodo('Mes anterior', hoy) == (date(2026, 11, 1), date(2026, 11, 30))
    assert vh.rango_periodo('Mes anterior', date(2026, 1, 10)) == (date(2025, 12, 1), date(2025, 12, 31))
    assert vh.rango_periodo('Últimos 30 días', hoy) == (date(2026, 11, 17), hoy)
    assert vh.rango_periodo('Este año', hoy) == (date(2026, 1, 1), hoy)
    assert vh.rango_periodo('Todo', hoy) == (None, None) and vh.rango_periodo('Personalizado', hoy) == (None, None)
    assert vh.parsear_fecha('05/03/2026') == date(2026, 3, 5) and vh.parsear_fecha('2026-03-05') == date(2026, 3, 5)
    assert vh.parsear_fecha('x') is None and vh.parsear_fecha('') is None


@caso('Exportar a Excel: hoja Ventas con totales y hoja Detalle con una línea por artículo')
def _():
    import tempfile
    from openpyxl import load_workbook
    app, S = armar_ventas()
    filas = vh.reunir_ventas(app)
    ruta = vh.exportar_excel(filas, os.path.join(tempfile.mkdtemp(), 'sub', 'hist.xlsx'))
    wb = load_workbook(ruta)
    ws, det = wb['Ventas'], wb['Detalle']
    assert [c.value for c in ws[1]][:4] == ['Fecha', 'Cliente', 'Tipo', 'Número']
    assert ws.max_row == len(filas) + 3 and ws.cell(row=ws.max_row, column=1).value == 'TOTALES'
    assert abs(ws.cell(row=ws.max_row, column=5).value - vh.totales_ventas(filas)['vendido']) < 0.001
    assert det.max_row == 1 + sum(len(f['items']) for f in filas)
    assert any(r[4] == 'Jeringa' for r in det.iter_rows(min_row=2, values_only=True))


@caso('Historial: la vista no cambia nada (mismos datos antes y después de leerla) y soporta datos vacíos')
def _():
    app, S = armar_ventas()
    antes = copy.deepcopy((app.facturas, app.resumenes, app.recibos, app.caja))
    vh.reunir_ventas(app)
    assert copy.deepcopy((app.facturas, app.resumenes, app.recibos, app.caja)) == antes
    vacia = nueva()
    assert vh.reunir_ventas(vacia) == []


@caso('Interfaz: Ventas se arma con las dos solapas, el selector de IVA y el panel de historial (con Tk simulado)')
def _():
    import tkinter as tk

    class Fake(tk.Frame):
        pass
    f = Fake()
    f.notebook = tk.Frame()
    f.clientes = []
    f.ventas_items = []
    f._gv_ventas_modificar = f._gv_ventas_quitar = f._gv_ventas_vaciar = f._gv_ventas_generar_remito = f._gv_ventas_finalizar = lambda: None
    f._gv_ventas_refresh = lambda: None
    vf._crear_tab_ventas(f)
    assert hasattr(f, 'ventas_subnotebook') and hasattr(f, 'ventas_iva_modo_var') and f.ventas_iva_modo_var.get() == vf.IVA_SEGUN_LISTA
    assert callable(getattr(f, '_gv52_hist_invalidar', None)) and callable(getattr(f, '_gv52_hist_recargar', None))
    f._gv52_hist_invalidar()                               # no debe fallar aunque la solapa no esté visible
    app, _S = armar_ventas()
    f2 = Fake()
    f2.notebook = tk.Frame()
    f2.clientes = app.clientes
    f2.ventas_items = []
    f2._gv_ventas_modificar = f2._gv_ventas_quitar = f2._gv_ventas_vaciar = f2._gv_ventas_generar_remito = f2._gv_ventas_finalizar = lambda: None
    f2._gv_ventas_refresh = lambda: None
    for nombre in ('facturas', 'resumenes', 'recibos', 'caja', '_cli_key_for_record'):
        setattr(f2, nombre, getattr(app, nombre))
    vf._crear_tab_ventas(f2)
    f2._gv52_hist_recargar()                               # arma la tabla con datos reales sin errores


def main() -> int:
    fallos = 0
    for nombre, ok, det in RES:
        print(('OK   ' if ok else 'FALLA'), nombre)
        if not ok:
            fallos += 1
            print('     ', det.replace('\n', '\n      '))
    print(f'\n{len(RES) - fallos}/{len(RES)} pruebas OK')
    return 1 if fallos else 0


if __name__ == '__main__':
    sys.exit(main())
