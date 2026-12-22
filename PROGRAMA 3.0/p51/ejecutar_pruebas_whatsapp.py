# -*- coding: utf-8 -*-
"""Pruebas del PASO 52: mensaje de WhatsApp por documento, "pendiente" y PDF listo para adjuntar.

No abre WhatsApp ni el Explorador: el orden de apertura se verifica con funciones simuladas.
Uso:  python ejecutar_pruebas_whatsapp.py
"""
from __future__ import annotations

import os
import sys
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import gv_core_whatsapp_envio as wa  # noqa: E402
import ejecutar_pruebas_ventas_facturar as t  # noqa: E402
import gv_core_ventas_facturar as vf  # noqa: E402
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


class AppCtaCte(t.AppPrueba):
    _calc_resumen = _ct_calc_resumen


def nueva():
    t._bind_app_class()
    backend, tmp, _ = t._build_local_backend()
    app = AppCtaCte(backend, tmp)
    t._seed_lab_data(app)
    vf.BASE_DIR = tmp
    app.clientes = t.nueva_app()[0].clientes
    return app


@caso('Texto del mensaje: cada documento, con y sin "pendiente", y genérico si no se conoce el tipo')
def _():
    assert wa.texto_whatsapp('factura') == 'Hola! Te envío la factura. Saludos!'
    assert wa.texto_whatsapp('factura', True) == 'Hola! Te envío la factura pendiente. Saludos!'
    assert wa.texto_whatsapp('recibo') == 'Hola! Te envío el recibo. Saludos!'
    assert wa.texto_whatsapp('resumen de cuenta', True) == 'Hola! Te envío el resumen de cuenta pendiente. Saludos!'
    assert wa.texto_whatsapp('remito') == 'Hola! Te envío el remito. Saludos!'
    assert wa.texto_whatsapp('orden de servicio', True) == 'Hola! Te envío la orden de servicio pendiente. Saludos!'
    assert wa.texto_whatsapp('Factura ') == 'Hola! Te envío la factura. Saludos!'
    assert wa.texto_whatsapp('', None) == 'Hola! Te envío el comprobante. Saludos!'
    assert wa.texto_whatsapp('algo raro', True) == 'Hola! Te envío el comprobante. Saludos!'
    assert wa.texto_whatsapp('factura', None) == 'Hola! Te envío la factura. Saludos!'


@caso('Factura: sin pago y pago parcial = pendiente; pago total = no pendiente; sin ítem de cuenta = neutro')
def _():
    app = nueva()
    _p, o1 = t.facturar(app, [t.item(qty=2, unit=100)], 'RI SA', [])
    assert wa.pendiente_factura(app, o1['rec']) is True
    _p, o2 = t.facturar(app, [t.item(qty=2, unit=100)], 'RI SA', [t.pago('Efectivo', 100.0)])
    assert wa.pendiente_factura(app, o2['rec']) is True
    _p, o3 = t.facturar(app, [t.item(qty=2, unit=100)], 'Mono Juan', [t.pago('Transferencia', 242.0)])
    assert wa.pendiente_factura(app, o3['rec']) is False
    _p, o4 = t.facturar(app, [t.item(unit=100)], '', [t.pago('Efectivo', 121.0)])           # consumidor final contado
    assert wa.pendiente_factura(app, o4['rec']) is False
    assert wa.pendiente_factura(app, {'id': 987654, 'cae': '1'}) is None
    assert wa.pendiente_factura(app, None) is None and wa.pendiente_factura(app, {}) is None
    # el mismo id con otro CAE no se confunde
    falsa = dict(o1['rec'])
    falsa['cae'] = '99999999999999'
    assert wa.pendiente_factura(app, falsa) is None


@caso('Factura pendiente que luego se cobra deja de figurar como pendiente')
def _():
    app = nueva()
    plan, o = t.facturar(app, [t.item(qty=1, unit=100)], 'RI SA', [])
    assert wa.pendiente_factura(app, o['rec']) is True
    cli = vf.buscar_cliente_exacto(app, 'RI SA')
    it = t.items_resumen(app, t.CUIT_RI)[0]
    vf._svc.svc_recibo_guardar(app, sel_norm=t.CUIT_RI, cliente=cli, pagos_actuales=[t.pago('Efectivo', 121.0)],
                               fecha='01/01/2026', observaciones='cobro posterior',
                               aplicado_a=[{'item_id': it['id'], 'tipo': 'FACTURA', 'numero': 'x'}])
    assert wa.pendiente_factura(app, o['rec']) is False


@caso('Resumen de cuenta: pendiente mientras el cliente tenga saldo; no pendiente cuando queda en cero')
def _():
    app = nueva()
    assert wa.pendiente_resumen(app, t.CUIT_RI) is False or wa.pendiente_resumen(app, t.CUIT_RI) is None
    t.facturar(app, [t.item(qty=1, unit=100)], 'RI SA', [])
    assert wa.pendiente_resumen(app, t.CUIT_RI) is True
    t.facturar(app, [t.item(qty=1, unit=100)], 'Mono Juan', [t.pago('Efectivo', 121.0)])
    assert wa.pendiente_resumen(app, t.CUIT_MONO) is False
    assert wa.pendiente_resumen(app, '') is None


@caso('Remito: pendiente si su ítem de cuenta corriente debe plata; "solo entrega" o sin datos = neutro')
def _():
    app = nueva()
    obj = app._res_get_obj('cli-rem')
    obj['items'] = [
        {'id': 501, 'monto': 100.0, 'iva_pct': 0.0, 'paid': False, 'stmt_num': None, 'origen_tipo': 'REMITO', 'origen_remito_id': 7},
        {'id': 502, 'monto': 50.0, 'iva_pct': 0.0, 'paid': True, 'stmt_num': None, 'origen_tipo': 'REMITO', 'origen_remito_id': 8},
    ]
    assert wa.pendiente_remito(app, {'cliente_key': 'cli-rem', 'ctacte_item_ids': [501]}) is True
    assert wa.pendiente_remito(app, {'cliente_key': 'cli-rem', 'ctacte_item_ids': [502]}) is False
    assert wa.pendiente_remito(app, {'cliente_key': 'cli-rem', 'ctacte_item_ids': [501, 502]}) is True
    assert wa.pendiente_remito(app, {'cliente_key': 'cli-rem', 'ctacte_item_ids': []}) is None
    assert wa.pendiente_remito(app, {'cliente_key': 'otro', 'ctacte_item_ids': [501]}) is None
    assert wa.pendiente_remito(app, None) is None


@caso('Orden de servicio: se detecta por su uid y se mide con su ítem de cuenta corriente')
def _():
    app = nueva()
    obj = app._res_get_obj('cli-os')
    obj['items'] = [{'id': 601, 'monto': 200.0, 'iva_pct': 21.0, 'paid': False, 'stmt_num': None, 'origen_orden_uid': 'OS-1'}]
    assert wa.pendiente_orden_servicio(app, {'uid': 'OS-1'}) is True
    obj['items'][0]['paid'] = True
    assert wa.pendiente_orden_servicio(app, {'uid': 'OS-1'}) is False
    assert wa.pendiente_orden_servicio(app, {'uid': 'OS-9'}) is None and wa.pendiente_orden_servicio(app, {}) is None
    assert wa.categoria_remito({'origen_orden_uid': 'OS-1'}) == 'orden de servicio'
    assert wa.categoria_remito({'origen': 'ORDEN_SERVICIO'}) == 'orden de servicio'
    assert wa.categoria_remito({'numero': '0001'}) == 'remito'


@caso('Envío: copia el PDF, abre el Explorador ANTES que el chat, el chat con el texto y teléfono correctos, y avisa Ctrl+V')
def _():
    pdf = os.path.join(tempfile.mkdtemp(), 'f.pdf')
    open(pdf, 'w').write('x')
    log, cola = [], []
    out = wa.enviar_whatsapp(
        None, telefono='3518107237', pdf_path=pdf, categoria='factura', pendiente=True,
        abrir_chat=lambda tel, txt: log.append(('chat', tel, txt)),
        abrir_explorador=lambda p: log.append(('explorador', p)),
        copiar=lambda p: log.append(('copiar', p)) or True,
        aviso=lambda txt: log.append(('aviso', txt)),
        programar=lambda ms, fn: cola.append((ms, fn)))
    assert [x[0] for x in log] == ['copiar', 'explorador'] and len(cola) == 1 and cola[0][0] > 0   # chat va diferido
    cola[0][1]()
    assert [x[0] for x in log] == ['copiar', 'explorador', 'chat', 'aviso']
    assert log[2] == ('chat', '3518107237', 'Hola! Te envío la factura pendiente. Saludos!')
    assert 'Ctrl+V' in log[3][1] and out == {'texto': 'Hola! Te envío la factura pendiente. Saludos!', 'copiado': True, 'explorador': True}


@caso('Envío: si no se puede copiar al portapapeles queda el Explorador con el archivo seleccionado y se avisa que lo arrastre')
def _():
    pdf = os.path.join(tempfile.mkdtemp(), 'r.pdf')
    open(pdf, 'w').write('x')
    log, cola = [], []
    out = wa.enviar_whatsapp(
        None, telefono='', pdf_path=pdf, categoria='recibo', pendiente=False,
        abrir_chat=lambda tel, txt: log.append(('chat', tel, txt)), abrir_explorador=lambda p: log.append(('explorador', p)),
        copiar=lambda p: False, aviso=lambda txt: log.append(('aviso', txt)), programar=lambda ms, fn: cola.append((ms, fn)))
    cola[0][1]()
    assert out['copiado'] is False and out['explorador'] is True
    assert log[-1][0] == 'aviso' and 'Arrastralo' in log[-1][1] and log[1] == ('chat', '', 'Hola! Te envío el recibo. Saludos!')


@caso('Envío: archivo inexistente -> abre igual el chat con el texto, sin copiar ni abrir el Explorador')
def _():
    log, cola = [], []
    out = wa.enviar_whatsapp(
        None, telefono='3511234567', pdf_path='/no/existe.pdf', categoria='remito', pendiente=None,
        abrir_chat=lambda tel, txt: log.append(('chat', tel, txt)), abrir_explorador=lambda p: log.append(('explorador', p)),
        copiar=lambda p: log.append(('copiar', p)) or True, aviso=lambda txt: log.append(('aviso', txt)),
        programar=lambda ms, fn: cola.append((ms, fn)))
    assert cola[0][0] == 0
    cola[0][1]()
    assert log == [('chat', '3511234567', 'Hola! Te envío el remito. Saludos!')] and out['copiado'] is False


@caso('Portapapeles: comando de PowerShell con la ruta bien escapada (incluye apóstrofes) y falla limpia fuera de Windows')
def _():
    pdf = os.path.join(tempfile.mkdtemp(), "Cliente O'Brien [1].pdf")
    open(pdf, 'w').write('x')
    assert wa.copiar_archivo_portapapeles(pdf) is False            # este entorno no es Windows
    assert wa.copiar_archivo_portapapeles('') is False and wa.copiar_archivo_portapapeles('/no/existe') is False
    capturado = {}

    class R:
        returncode = 0

    def falso_run(cmd, **kw):
        capturado['cmd'] = cmd
        capturado['kw'] = kw
        return R()
    plat, run = wa.sys.platform, wa.subprocess.run
    wa.sys.platform, wa.subprocess.run = 'win32', falso_run
    try:
        assert wa.copiar_archivo_portapapeles(pdf) is True
        assert capturado['cmd'][0] == 'powershell' and 'Set-Clipboard -LiteralPath' in capturado['cmd'][-1]
        assert "O''Brien [1].pdf'" in capturado['cmd'][-1] and capturado['kw']['timeout'] > 0
        R.returncode = 1
        assert wa.copiar_archivo_portapapeles(pdf) is False

        def explota(cmd, **kw):
            raise OSError('sin powershell')
        wa.subprocess.run = explota
        assert wa.copiar_archivo_portapapeles(pdf) is False
    finally:
        wa.sys.platform, wa.subprocess.run = plat, run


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
