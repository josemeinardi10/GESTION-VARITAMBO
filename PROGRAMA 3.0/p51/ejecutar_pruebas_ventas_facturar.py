# -*- coding: utf-8 -*-
"""Pruebas del PASO 50 (FACTURAR desde Ventas).

Ejecuta la lógica REAL del programa (svc_factura_guardar, svc_recibo_guardar,
resúmenes de cuenta, caja) sobre un backend JSON temporal. ARCA, la impresión de
PDF y CHEQUES.xlsx se simulan: NO se emite ninguna factura real.

Uso:  python ejecutar_pruebas_ventas_facturar.py
"""
from __future__ import annotations

import copy
import os
import sys
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import gv_core_ventas_facturar as vf  # noqa: E402
from gv_core_regression_tests import _RegressionApp, _bind_app_class, _build_local_backend, _seed_lab_data  # noqa: E402
from gv_core_regression_tests import _lab_seed_compra  # noqa: E402
from gv_core_fiscal import _cli_key_for_record  # noqa: E402
from gv_core_facturacion import _fact_cliente_storage_key as _fcsk  # noqa: E402
from gv_core_ctacte import _res_actualizar_stmts_pagados as _rasp  # noqa: E402
import gv_core_services as svc  # noqa: E402


def _cuit(base10: str) -> str:
    pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]
    t = sum(int(base10[i]) * pesos[i] for i in range(10))
    d = 11 - (t % 11)
    d = 0 if d == 11 else (9 if d == 10 else d)
    return base10 + str(d)


CUIT_RI = _cuit('3050000001')
CUIT_MONO = _cuit('2030000002')
CUIT_EXE = _cuit('3060000003')
CUIT_CF = _cuit('2040000004')
CUIT_NA = _cuit('3070000005')


class AppPrueba(_RegressionApp):
    """App de laboratorio + puntos de integración simulados."""
    _cli_key_for_record = staticmethod(_cli_key_for_record)
    _fact_cliente_storage_key = _fcsk
    _res_actualizar_stmts_pagados = _rasp

    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.arca_calls = 0
        self.arca_falla = False
        self.arca_payloads = []
        self.pdf_calls = 0
        self.store_falla = 0
        self.recibo_pdfs = 0
        self.cheques_excel = []
        self.ultimo_nro = {}
        self.remitos = {'_meta': {'next_id': 1}, 'items': []}

    def _save_resumenes(self):
        svc._persist_payloads(self, {'resumenes': self.resumenes})

    def _fac_talonarios_para_tipo(self, tipo):
        return [{'id': 'PV0001', 'nombre': 'Talonario PV 0001', 'pto_vta': 1}]

    def _afip_emitir_cae_wsfev1(self, **kw):
        self.arca_calls += 1
        self.arca_payloads.append(kw)
        if self.arca_falla:
            raise RuntimeError('10015: simulado - ARCA no disponible')
        k = (kw['tipo_cbte'], kw['pto_vta'])
        self.ultimo_nro[k] = self.ultimo_nro.get(k, 0) + 1
        return {'pto_vta': kw['pto_vta'], 'cbte_nro': self.ultimo_nro[k], 'cae': f"7000000{self.arca_calls:07d}",
                'cae_vto': '20261208', 'resultado': 'A', 'reproceso': 'N', 'observaciones': [], 'eventos': []}

    def _fac_pdf(self, cli, data):
        self.pdf_calls += 1
        path = os.path.join(self._workspace, f"fac_{data['tipo'].replace(' ', '_')}_{data['nro']}.pdf")
        with open(path, 'w') as fh:
            fh.write('pdf')
        return path

    def _fac_store(self, cli, data, pdf_path):
        if self.store_falla > 0:
            self.store_falla -= 1
            raise RuntimeError('error simulado de guardado')
        return svc.svc_factura_guardar(self, cli=cli, data=data, pdf_path=pdf_path)

    def _generar_pdf_recibo(self, cliente, recibo):
        self.recibo_pdfs += 1
        p = os.path.join(self._workspace, f"recibo_{recibo['numero']}.pdf")
        with open(p, 'w') as fh:
            fh.write('pdf')
        return p

    def _append_cheques_excel(self, rows):
        self.cheques_excel.extend(rows)


def nueva_app():
    _bind_app_class()
    backend, tmp, _ = _build_local_backend()
    app = AppPrueba(backend, tmp)
    _seed_lab_data(app)
    vf.BASE_DIR = tmp
    clientes = [
        {'id': 10, 'nombre': 'RI SA', 'cuit': CUIT_RI, 'cond_iva': 'Responsable Inscripto', 'direccion': 'X 1'},
        {'id': 11, 'nombre': 'Mono Juan', 'cuit': CUIT_MONO, 'cond_iva': 'Monotributo'},
        {'id': 12, 'nombre': 'Exento SRL', 'cuit': CUIT_EXE, 'cond_iva': 'Exento'},
        {'id': 13, 'nombre': 'CF Registrado', 'cuit': CUIT_CF, 'cond_iva': 'Consumidor Final'},
        {'id': 14, 'nombre': 'CF Sin Cuit', 'cuit': '', 'cond_iva': 'Consumidor Final', '_uid': 'cli-sincuit-1'},
        {'id': 15, 'nombre': 'No Alcanzado', 'cuit': CUIT_NA, 'cond_iva': 'IVA No Alcanzado'},
        {'id': 16, 'nombre': 'Exterior SA', 'cuit': '', 'cond_iva': 'Cliente del Exterior'},
        {'id': 17, 'nombre': 'RI Sin Cuit', 'cuit': '', 'cond_iva': 'Responsable Inscripto'},
        {'id': 18, 'nombre': 'Cuit Malo', 'cuit': '20111111111', 'cond_iva': 'Responsable Inscripto'},
        {'id': 19, 'nombre': 'Sin Cond', 'cuit': CUIT_RI, 'cond_iva': ''},
    ]
    app.clientes = clientes
    return app, tmp


def item(desc='Art', qty=1.0, unit=100.0, pct=21.0, pid=None, cod='A1'):
    return {'codigo': cod, 'desc': desc, 'qty': qty, 'unit': unit, 'iva_pct': pct, 'producto_id': pid}


def pago(medio, monto, **k):
    d = {'fecha': '01/01/2026', 'forma_pago': medio, 'monto': monto, 'detalle': medio}
    d.update(k)
    return d


def facturar(app, items, nombre, pagos=()):
    res = vf.armar_plan(app, items, nombre)
    assert res['ok'], res
    plan = res['plan']
    err = vf.aplicar_pagos_al_plan(plan, list(pagos))
    assert not err, err
    out = vf.fase_arca(app, plan)
    assert out['ok'], out
    vf.registrar_resultado_arca(plan, out['resp'])
    return plan, vf.fase_registro(app, plan)


def todas_facturas(app):
    rows = list(app.facturas.get('consumidor_final', []))
    for l in app.facturas.get('clientes', {}).values():
        rows.extend(l)
    return rows


def items_resumen(app, key):
    return list(app._res_get_obj(key).get('items', []))


def caja_total(app):
    return round(sum(float(m.get('debe', 0) or 0) - float(m.get('haber', 0) or 0) for m in app.caja.get('movs', [])), 2)


def snapshot(app):
    return copy.deepcopy((app.facturas, app.resumenes, app.recibos, app.caja, app.stock_movimientos))


RESULTADOS: list[tuple[str, bool, str]] = []


def caso(nombre):
    def deco(fn):
        try:
            fn()
            RESULTADOS.append((nombre, True, ''))
        except Exception as exc:
            RESULTADOS.append((nombre, False, f'{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}'))
        return fn
    return deco


# ----------------------------------------------------------------------------
@caso('Comprobante según condición fiscal (RI->A, Mono->A, Exento/CF/No alcanzado->B)')
def _():
    app, _t = nueva_app()
    esperado = {'RI SA': ('Factura A', 1, 80), 'Mono Juan': ('Factura A', 6, 80), 'Exento SRL': ('Factura B', 4, 80),
                'CF Registrado': ('Factura B', 5, 80), 'CF Sin Cuit': ('Factura B', 5, 99), 'No Alcanzado': ('Factura B', 15, 80)}
    for nombre, (tipo, cid, dt) in esperado.items():
        r = vf.resolver_comprobante(vf.buscar_cliente_exacto(app, nombre))
        assert r['ok'], (nombre, r)
        assert (r['tipo'], r['cond_id'], r['doc_tipo']) == (tipo, cid, dt), (nombre, r)
    r = vf.resolver_comprobante(None)
    assert r['ok'] and r['tipo'] == 'Factura B' and r['doc_tipo'] == 99 and r['doc_nro'] == 0 and r['cond_id'] == 5


@caso('Casos que se bloquean: exterior, RI sin CUIT, CUIT inválido, sin condición con CUIT')
def _():
    app, _t = nueva_app()
    for nombre in ('Exterior SA', 'RI Sin Cuit', 'Cuit Malo', 'Sin Cond'):
        r = vf.resolver_comprobante(vf.buscar_cliente_exacto(app, nombre))
        assert not r['ok'] and r['error'], nombre
    assert not vf.armar_plan(app, [item()], 'Cliente que no existe')['ok']


@caso('Cliente con CUIT SIN pago: factura en Resumen una sola vez, pendiente, sin recibo ni caja')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=2, unit=100)], 'RI SA')
    assert out['ok'], out
    assert out['estado_pago'] == vf.ESTADO_PENDIENTE and out['pagado'] == 0 and out['saldo'] == 242.0
    its = items_resumen(app, CUIT_RI)
    assert len(its) == 1 and its[0]['auto_factura'] and its[0]['origen_factura_id'] == out['rec']['id']
    assert 'Factura A' in its[0]['factura'] and out['rec']['tipo'] == 'Factura A'
    assert abs(its[0]['total_factura'] - 242.0) < 0.01 and not its[0]['paid']
    assert app.recibo_pdfs == 0 and not app.recibos.get('clientes', {}).get(CUIT_RI)
    assert caja_total(app) == 0
    assert app.arca_payloads[0]['cond_iva_receptor_id'] == 1 and app.arca_payloads[0]['doc_tipo'] == 80
    assert not vf.listar_pendientes()


@caso('Pago PARCIAL: recibo imputado, saldo correcto, factura parcialmente pagada')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=2, unit=100)], 'RI SA', [pago('Efectivo', 100.0)])
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_PARCIAL, out
    assert out['pagado'] == 100.0 and out['saldo'] == 142.0
    it = items_resumen(app, CUIT_RI)[0]
    assert not it['paid'] and abs(vf._pagado_item(it) - 100.0) < 0.01
    assert len(app.recibos['clientes'][CUIT_RI]) == 1 and app.recibo_pdfs == 1
    assert caja_total(app) == 100.0
    assert len(items_resumen(app, CUIT_RI)) == 1


@caso('Pago TOTAL: factura cancelada (paid) y recibo único')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=2, unit=100)], 'RI SA', [pago('Transferencia', 242.0)])
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_CANCELADA and out['saldo'] == 0
    it = items_resumen(app, CUIT_RI)[0]
    assert it['paid'] and it['paid_by'].startswith('RECIBO:')
    assert len(app.recibos['clientes'][CUIT_RI]) == 1
    assert caja_total(app) == 0, 'la transferencia no debe tocar Caja (criterio existente de Recibos)'


@caso('Pago combinado efectivo+transferencia+cheque: Caja sólo efectivo, cheque a CHEQUES.xlsx')
def _():
    app, _t = nueva_app()
    pagos = [pago('Efectivo', 100.0), pago('Transferencia', 50.0),
             pago('Cheque', 92.0, cheque_numero='123', cheque_banco='Nación', cheque_emision='01/01/2026', cheque_vencimiento='01/02/2026')]
    plan, out = facturar(app, [item(qty=2, unit=100)], 'RI SA', pagos)
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_CANCELADA
    assert caja_total(app) == 100.0
    assert len(app.cheques_excel) == 1 and str(app.cheques_excel[0]['numero']) == '123'
    assert len(app.recibos['clientes'][CUIT_RI]) == 1


@caso('ECHEQ parcial')
def _():
    app, _t = nueva_app()
    pagos = [pago('ECHEQ', 50.0, cheque_numero='E-9', cheque_banco='Galicia', cheque_emision='', cheque_vencimiento='')]
    plan, out = facturar(app, [item()], 'Mono Juan', pagos)
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_PARCIAL and out['rec']['tipo'] == 'Factura A'
    assert len(app.cheques_excel) == 1


@caso('Cliente SIN CUIT (clave interna): factura en su Resumen y pago total')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=1, unit=100)], 'CF Sin Cuit', [pago('Efectivo', 121.0)])
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_CANCELADA and out['rec']['tipo'] == 'Factura B'
    assert plan['cli_key'] == 'cli-sincuit-1'
    its = items_resumen(app, 'cli-sincuit-1')
    assert len(its) == 1 and its[0]['paid'] and its[0]['origen_factura_id'] == out['rec']['id']
    assert app.arca_payloads[0]['doc_tipo'] == 99 and app.arca_payloads[0]['doc_nro'] == 0


@caso('Alícuotas mezcladas (21 + 10,5): el bruto del resumen = total y el pago total cancela')
def _():
    app, _t = nueva_app()
    its = [item(qty=1, unit=100, pct=21.0, cod='A'), item(desc='B', qty=3, unit=33.33, pct=10.5, cod='B')]
    tot = vf.calcular_totales(vf.normalizar_items(its)[0])
    plan, out = facturar(app, its, 'RI SA', [pago('Efectivo', tot['total'])])
    assert out['ok'] and out['estado_pago'] == vf.ESTADO_CANCELADA, out
    it = items_resumen(app, CUIT_RI)[0]
    assert abs(vf._bruto_item(app, CUIT_RI, it) - tot['total']) <= 0.011
    assert it['paid']


@caso('Alícuota no admitida por ARCA se rechaza antes de emitir')
def _():
    app, _t = nueva_app()
    assert not vf.armar_plan(app, [item(pct=18.0)], '')['ok']
    assert app.arca_calls == 0


@caso('Falla de ARCA: NO queda ningún movimiento (facturas, resumen, recibos, caja, stock)')
def _():
    app, _t = nueva_app()
    antes = snapshot(app)
    app.arca_falla = True
    res = vf.armar_plan(app, [item()], 'RI SA')
    plan = res['plan']
    assert not vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 50.0)])
    out = vf.fase_arca(app, plan)
    assert not out['ok'] and 'ARCA' in out['error']
    assert snapshot(app) == antes and not vf.listar_pendientes() and app.pdf_calls == 0


@caso('Falla al guardar después del CAE: se reanuda sin re-emitir ni duplicar')
def _():
    app, _t = nueva_app()
    res = vf.armar_plan(app, [item(qty=2, unit=100)], 'RI SA')
    plan = res['plan']
    vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 100.0)])
    vf.registrar_resultado_arca(plan, vf.fase_arca(app, plan)['resp'])
    app.store_falla = 1
    out1 = vf.fase_registro(app, plan)
    assert not out1['ok'] and out1['stage'] == 'GUARDADO'
    assert len(vf.listar_pendientes()) == 1 and not todas_facturas(app)
    # reanudar desde el archivo de pendientes (como tras reiniciar el programa)
    plan2 = vf.listar_pendientes()[0]
    out2 = vf.fase_registro(app, plan2)
    assert out2['ok'], out2
    assert app.arca_calls == 1, 'no debe volver a pedir CAE'
    assert len(todas_facturas(app)) == 1 and len(items_resumen(app, CUIT_RI)) == 1
    assert len(app.recibos['clientes'][CUIT_RI]) == 1 and caja_total(app) == 100.0
    assert not vf.listar_pendientes()
    # reanudar OTRA vez (doble clic / reintento): no duplica nada
    out3 = vf.fase_registro(app, copy.deepcopy(plan2))
    assert out3['ok']
    assert len(todas_facturas(app)) == 1 and len(items_resumen(app, CUIT_RI)) == 1
    assert len(app.recibos['clientes'][CUIT_RI]) == 1 and caja_total(app) == 100.0


@caso('Falla del recibo después de guardar la factura: reintento crea UN solo recibo')
def _():
    app, _t = nueva_app()
    res = vf.armar_plan(app, [item(qty=1, unit=100)], 'RI SA')
    plan = res['plan']
    vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 121.0)])
    vf.registrar_resultado_arca(plan, vf.fase_arca(app, plan)['resp'])
    original = svc.svc_recibo_guardar
    llamadas = {'n': 0}

    def falla_una_vez(*a, **k):
        llamadas['n'] += 1
        if llamadas['n'] == 1:
            raise RuntimeError('recibo simulado caído')
        return original(*a, **k)
    vf._svc.svc_recibo_guardar = falla_una_vez
    try:
        out1 = vf.fase_registro(app, plan)
        assert not out1['ok'] and out1['stage'] == 'COBRO'
        assert len(todas_facturas(app)) == 1 and len(items_resumen(app, CUIT_RI)) == 1
        assert not app.recibos['clientes'].get(CUIT_RI)
        out2 = vf.fase_registro(app, plan)
        assert out2['ok'] and out2['estado_pago'] == vf.ESTADO_CANCELADA
        out3 = vf.fase_registro(app, copy.deepcopy(plan))
        assert out3['ok']
    finally:
        vf._svc.svc_recibo_guardar = original
    assert len(app.recibos['clientes'][CUIT_RI]) == 1 and caja_total(app) == 121.0
    assert app.arca_calls == 1


@caso('Dos facturas seguidas al mismo cliente: números distintos, 2 ítems, sin cruce de pagos')
def _():
    app, _t = nueva_app()
    _p1, o1 = facturar(app, [item(unit=100)], 'RI SA', [pago('Efectivo', 121.0)])
    _p2, o2 = facturar(app, [item(unit=200)], 'RI SA', [pago('Efectivo', 100.0)])
    its = items_resumen(app, CUIT_RI)
    assert len(its) == 2 and o1['rec']['nro'] != o2['rec']['nro']
    assert its[0]['paid'] and not its[1]['paid'] and abs(vf._pagado_item(its[1]) - 100.0) < 0.01
    assert o2['estado_pago'] == vf.ESTADO_PARCIAL


@caso('Consumidor Final anónimo (FACTURAR): se genera RECIBO normal; Caja una sola vez; sin crear clientes')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=1, unit=100)], '', [pago('Efectivo', 121.0)])
    assert out['ok'] and out['rec']['tipo'] == 'Factura B' and out['estado_pago'] == vf.ESTADO_CANCELADA
    assert caja_total(app) == 121.0 and len(app.caja['movs']) == 1
    assert out['recibo'] and out['recibo']['numero'] and os.path.exists(out['recibo']['ruta_pdf'])
    assert len(app.recibos['clientes'][vf.CF_KEY]) == 1 and app.recibo_pdfs == 1
    its = items_resumen(app, vf.CF_KEY)
    assert len(its) == 1 and its[0]['paid'] and its[0]['origen_factura_id'] == out['rec']['id']
    assert len(app.facturas['consumidor_final']) == 1 and len(app.clientes) == 10
    # reanudar no duplica Caja ni recibo
    vf.fase_registro(app, copy.deepcopy(plan))
    assert caja_total(app) == 121.0 and len(app.caja['movs']) == 1
    assert len(app.recibos['clientes'][vf.CF_KEY]) == 1 and len(items_resumen(app, vf.CF_KEY)) == 1


@caso('Consumidor Final anónimo: efectivo + transferencia -> Caja sólo el efectivo')
def _():
    app, _t = nueva_app()
    plan, out = facturar(app, [item(qty=1, unit=100)], '', [pago('Efectivo', 21.0), pago('Transferencia', 100.0)])
    assert out['ok'] and caja_total(app) == 21.0 and len(app.caja['movs']) == 1
    rc = app.recibos['clientes'][vf.CF_KEY][0]
    assert [i['forma_pago'] for i in rc['items']] == ['Efectivo', 'Transferencia'] and out['recibo']['numero']
    vf.fase_registro(app, copy.deepcopy(plan))
    assert caja_total(app) == 21.0 and len(app.caja['movs']) == 1 and len(app.recibos['clientes'][vf.CF_KEY]) == 1


@caso('Consumidor Final anónimo: sin pago o pago parcial se rechaza')
def _():
    app, _t = nueva_app()
    plan = vf.armar_plan(app, [item()], '')['plan']
    assert vf.aplicar_pagos_al_plan(plan, [])
    assert vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 10.0)])
    assert not vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 121.0)])


@caso('Pagos inválidos: exceso, cheque sin datos, medio desconocido')
def _():
    app, _t = nueva_app()
    plan = vf.armar_plan(app, [item()], 'RI SA')['plan']
    assert vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', 500.0)])
    assert vf.aplicar_pagos_al_plan(plan, [pago('Cheque', 10.0)])
    assert vf.aplicar_pagos_al_plan(plan, [pago('Bitcoin', 10.0)])
    assert not vf.aplicar_pagos_al_plan(plan, [])


@caso('Stock: la venta descuenta una sola vez, también tras reanudar')
def _():
    app, _t = nueva_app()
    _c, pid = _lab_seed_compra(app, cantidad=10.0, costo_unitario=50.0)
    res = vf.armar_plan(app, [item(qty=2, unit=100, pid=pid, cod='P-100')], 'RI SA')
    plan = res['plan']
    vf.aplicar_pagos_al_plan(plan, [])
    vf.registrar_resultado_arca(plan, vf.fase_arca(app, plan)['resp'])
    n0 = len(app.stock_movimientos.get('movs', []))
    out = vf.fase_registro(app, plan)
    assert out['ok']
    n1 = len(app.stock_movimientos.get('movs', []))
    vf.fase_registro(app, copy.deepcopy(plan))
    assert len(app.stock_movimientos.get('movs', [])) == n1 and n1 >= n0


@caso('Leyenda RG 5022 en Factura A a monotributista (y no en otros)')
def _():
    base = lambda self, cli, data: ['x']  # noqa: E731
    w = vf._leyendas_con_monotributo(base)
    assert vf.LEYENDA_MONOTRIBUTO in w(None, {'cond_iva': 'Monotributo'}, {'tipo': 'Factura A'})
    assert vf.LEYENDA_MONOTRIBUTO not in w(None, {'cond_iva': 'Responsable Inscripto'}, {'tipo': 'Factura A'})
    assert vf.LEYENDA_MONOTRIBUTO not in w(None, {'cond_iva': 'Consumidor Final'}, {'tipo': 'Factura B'})


@caso('Vuelto: paga 10000 una venta de 8596 -> se registra sólo el total y se informa el vuelto')
def _():
    app, _t = nueva_app()
    total = 8596.0
    unit = round(total / 1.21, 2)
    its = [item(qty=1, unit=unit)]
    tot = vf.calcular_totales(vf.normalizar_items(its)[0])['total']
    vuelto = round(10000.0 - tot, 2)
    pg = [pago('Efectivo', tot, _vuelto=vuelto, _recibido=10000.0)]
    for nombre in ('RI SA', ''):
        plan = vf.armar_plan(app, its, nombre)['plan']
        assert not vf.aplicar_pagos_al_plan(plan, copy.deepcopy(pg))
        assert plan['vuelto'] == vuelto and plan['recibido_efectivo'] == 10000.0
        assert all(not k.startswith('_') for p in plan['pagos'] for k in p)
        assert 'VUELTO A DAR' in vf.texto_resumen_confirmacion(plan)
        vf.registrar_resultado_arca(plan, vf.fase_arca(app, plan)['resp'])
        out = vf.fase_registro(app, plan)
        assert out['ok'] and out['estado_pago'] == vf.ESTADO_CANCELADA and out['pagado'] == tot
    assert caja_total(app) == round(tot * 2, 2), caja_total(app)


@caso('FINALIZAR VENTA: sin pago, parcial, total y vuelto (un ítem por artículo y un solo recibo)')
def _():
    app, _t = nueva_app()
    cli = vf.buscar_cliente_exacto(app, 'RI SA')
    its = [item(qty=2, unit=100, cod='A'), item(desc='B', qty=1, unit=50, pct=10.5, cod='B')]
    sub, iva, total = vf.totales_carrito(its)
    assert (sub, iva, total) == (250.0, 47.25, 297.25), (sub, iva, total)

    def venta(pagos):
        plan = {'tot': {'neto': sub, 'iva': iva, 'total': total}, 'cli_key': CUIT_RI, 'pagos': [],
                'cli_fiscal': {'nombre': 'RI SA'}}
        assert not vf.aplicar_pagos_al_plan(plan, pagos)
        return plan, vf.registrar_venta(app, plan, cli, CUIT_RI, its)
    n0 = len(items_resumen(app, CUIT_RI))
    plan, out = venta([])                                   # sin pago
    assert out['recibo'] is None and len(items_resumen(app, CUIT_RI)) == n0 + 2 and caja_total(app) == 0
    plan, out = venta([pago('Efectivo', 100.0)])            # parcial
    assert out['recibo']['numero'] and caja_total(app) == 100.0
    # total con vuelto: recibe 500 por 297,25 -> se registra 297,25
    plan, out = venta([pago('Efectivo', total, _vuelto=round(500 - total, 2), _recibido=500.0)])
    assert plan['vuelto'] == 202.75 and caja_total(app) == round(100.0 + total, 2)
    assert 'VUELTO' in vf.texto_confirmacion_venta(plan)
    assert len(app.recibos['clientes'][CUIT_RI]) == 2 and app.recibo_pdfs == 2
    assert out['recibo']['ruta_pdf'] and os.path.exists(out['recibo']['ruta_pdf'])


@caso('FINALIZAR VENTA sin cliente (contado): RECIBO + comprobante; efectivo con vuelto, transferencia, cheque y combinado')
def _():
    app, _t = nueva_app()
    its = [item(qty=1, unit=100, cod='A')]
    _s, _i, total = vf.totales_carrito(its)
    n_clientes = len(app.clientes)

    def venta(pagos):
        plan = {'tot': {'neto': _s, 'iva': _i, 'total': total}, 'cli_key': '', 'pagos': [], 'fecha': '30/11/2026',
                'cli_fiscal': {'nombre': 'CONSUMIDOR FINAL'}}
        err = vf.aplicar_pagos_al_plan(plan, pagos)
        return plan, err
    assert venta([])[1] and venta([pago('Efectivo', 10.0)])[1]
    plan, err = venta([pago('Efectivo', total, _vuelto=79.0, _recibido=200.0)])
    assert not err and plan['vuelto'] == 79.0
    out = vf.registrar_venta_contado(app, plan, its)
    assert caja_total(app) == total and out['comprobante'] and os.path.exists(out['comprobante'])
    ref = plan['venta_ref']
    assert out['recibo']['numero'] and os.path.exists(out['recibo']['ruta_pdf'])
    vf.registrar_venta_contado(app, plan, its)            # repetir NO duplica Caja ni recibo
    assert caja_total(app) == total and len(app.caja['movs']) == 1 and len(app.recibos['clientes'][vf.CF_KEY]) == 1
    import pdfplumber
    txt = ' '.join((pg.extract_text() or '') for pg in pdfplumber.open(out['comprobante']).pages)
    assert 'COMPROBANTE DE VENTA' in txt and 'no válido como factura' in txt.lower() and ref in txt and 'Vuelto' in txt
    assert f"Recibo N°: {out['recibo']['numero']}" in txt
    plan, err = venta([pago('Transferencia', total)])
    assert not err
    vf.registrar_venta_contado(app, plan, its)
    assert caja_total(app) == total
    plan, err = venta([pago('Cheque', total, cheque_numero='77', cheque_banco='Provincia', cheque_emision='', cheque_vencimiento='')])
    assert not err
    vf.registrar_venta_contado(app, plan, its)
    assert len(app.cheques_excel) == 1 and caja_total(app) == total
    plan, err = venta([pago('Efectivo', 50.0), pago('Transferencia', round(total - 50.0, 2))])
    assert not err
    vf.registrar_venta_contado(app, plan, its)
    assert caja_total(app) == round(total + 50.0, 2)
    assert len(app.recibos['clientes'][vf.CF_KEY]) == 4 and len(app.clientes) == n_clientes
    assert all(i['paid'] for i in items_resumen(app, vf.CF_KEY))


@caso('Si existe un cliente llamado CONSUMIDOR FINAL en Clientes, sus recibos van a esa cuenta')
def _():
    app, _t = nueva_app()
    app.clientes.append({'id': 99, 'nombre': 'CONSUMIDOR FINAL', 'cuit': '', 'cond_iva': 'Consumidor Final', '_uid': 'cf-cargado'})
    key, cli = vf.cuenta_consumidor_final(app)
    assert key == 'cf-cargado' and cli['nombre'] == 'CONSUMIDOR FINAL'
    its = [item(qty=1, unit=100)]
    _s, _i, total = vf.totales_carrito(its)
    plan = {'tot': {'neto': _s, 'iva': _i, 'total': total}, 'cli_key': '', 'pagos': [], 'fecha': '30/11/2026',
            'cli_fiscal': {'nombre': 'CONSUMIDOR FINAL'}}
    assert not vf.aplicar_pagos_al_plan(plan, [pago('Efectivo', total)])
    out = vf.registrar_venta_contado(app, plan, its)
    assert len(app.recibos['clientes']['cf-cargado']) == 1 and out['rec_key'] == 'cf-cargado'
    assert vf.CF_KEY not in app.recibos.get('clientes', {})


@caso('Cliente cargado: FACTURAR y FINALIZAR siempre generan recibo cuando hay cobro (y ninguno si no hay)')
def _():
    app, _t = nueva_app()
    _p, o1 = facturar(app, [item()], 'RI SA', [pago('Efectivo', 50.0)])
    assert o1['recibo']['numero'] and os.path.exists(o1['recibo']['ruta_pdf'])
    _p, o2 = facturar(app, [item()], 'Mono Juan', [])
    assert o2['recibo'] is None
    cli = vf.buscar_cliente_exacto(app, 'Exento SRL')
    plan = {'tot': {'neto': 100.0, 'iva': 21.0, 'total': 121.0}, 'cli_key': CUIT_EXE, 'pagos': [], 'cli_fiscal': {'nombre': 'Exento SRL'}}
    assert not vf.aplicar_pagos_al_plan(plan, [pago('Transferencia', 121.0)])
    o3 = vf.registrar_venta(app, plan, cli, CUIT_EXE, [item()])
    assert o3['recibo']['numero'] and os.path.exists(o3['recibo']['ruta_pdf'])


@caso('Estado de pago')
def _():
    assert vf.estado_pago(100, 0) == vf.ESTADO_PENDIENTE
    assert vf.estado_pago(100, 40) == vf.ESTADO_PARCIAL
    assert vf.estado_pago(100, 100) == vf.ESTADO_CANCELADA
    assert vf.estado_pago(100, 99.995) == vf.ESTADO_CANCELADA


def main() -> int:
    fallos = 0
    for nombre, ok, det in RESULTADOS:
        print(('OK   ' if ok else 'FALLA'), nombre)
        if not ok:
            fallos += 1
            print('     ', det.replace('\n', '\n      '))
    print(f'\n{len(RESULTADOS) - fallos}/{len(RESULTADOS)} pruebas OK')
    return 1 if fallos else 0


if __name__ == '__main__':
    sys.exit(main())
