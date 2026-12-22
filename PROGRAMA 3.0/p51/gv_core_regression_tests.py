# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import tempfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg
from gv_core_ctacte import _calc_resumen as _ct_calc_resumen
from gv_core_ctacte import _rec_list as _ct_rec_list
from gv_core_ctacte import _res_get_obj as _ct_res_get_obj
from gv_core_facturacion import _fact_is_cf as _fact_is_cf_impl
from gv_core_facturacion import _fact_next_num as _fact_next_num_impl
from gv_core_services import (
    caja_reporte_por_periodo,
    caja_resumen_operativo,
    compras_reporte_por_periodo,
    compras_reporte_por_proveedor,
    compras_reporte_por_rubro,
    productos_alertas_stock,
    productos_resumen_valorizacion,
    stock_costos_gerenciales_producto,
    stock_costos_gerenciales_rubro,
    stock_costos_resumen_ejecutivo,
    stock_costos_variacion,
    stock_reporte_costo_periodo,
    stock_reporte_diferencias,
    stock_reporte_movimientos,
    svc_compra_agregar,
    svc_compra_marcar_comprado,
    svc_factura_guardar,
    svc_resumen_eliminar,
    svc_resumen_generar,
    svc_stock_movimiento_guardar,
)
from gv_data_backend import DEFAULT_COLLECTIONS, bind_data_backend_methods, create_data_backend, save_backend_config


REPORTES_TESTS_DIR = os.path.join(cfg.BASE_DIR, 'REPORTES', 'TESTS_REGRESION')


_COLLECTION_FILENAMES = {
    'listas': 'listas_guardadas.json',
    'productos': 'productos.json',
    'stock_movimientos': 'stock_movimientos.json',
    'clientes': 'clientes.json',
    'proveedores': 'proveedores.json',
    'resumenes': 'resumenes_cuenta.json',
    'recibos': 'recibos.json',
    'facturas': 'facturas.json',
    'caja': 'caja.json',
    'compras': 'compras.json',
}


class _RegressionApp:
    _res_get_obj = _ct_res_get_obj
    _rec_list = _ct_rec_list
    _calc_resumen = _ct_calc_resumen
    _fact_next_num = _fact_next_num_impl
    _fact_is_cf = _fact_is_cf_impl

    def __init__(self, backend, workspace: str):
        self.data_backend = backend
        self._workspace = workspace
        self._dolar_bna_venta = 0.0
        self.empresa_nombre = str(getattr(cfg, 'EMPRESA_NOMBRE', '') or 'Empresa prueba')
        self.empresa_lineas = list(getattr(cfg, 'EMPRESA_LINEAS', []) or [])
        self.empresa_cuit = str(getattr(cfg, 'EMPRESA_CUIT', '') or '')
        self.empresa_cond_iva = 'Responsable Inscripto'
        self.empresa_ingresos_brutos = str(getattr(cfg, 'EMPRESA_INGRESOS_BRUTOS', '') or '')
        self.empresa_inicio_actividades = str(getattr(cfg, 'EMPRESA_INICIO_ACTIVIDADES', '') or '')
        self.res_sel_norm = ''
        self.prov_sel_norm = ''
        # PASO 50: svc_factura_guardar toma un snapshot de 'remitos'; el laboratorio no lo definía.
        self.remitos = {'_meta': {'next_id': 1}, 'items': []}
        self._load_all()

    def _load_all(self):
        self.listas = self._repo_load_listas()
        self.productos = self._repo_load_productos()
        self.stock_movimientos = self._repo_load_stock_movimientos()
        self.clientes = self._repo_load_clientes()
        self.resumenes = self._repo_load_resumenes()
        self.recibos = self._repo_load_recibos()
        self.facturas = self._repo_load_facturas()
        self.caja = self._repo_load_caja()
        self.compras = self._repo_load_compras()
        self.provdb = self._repo_load_proveedores()
        self.proveedores = list((self.provdb or {}).get('proveedores', []) or [])

    def update_idletasks(self):
        return None

    def after_idle(self, fn, *args):
        if callable(fn):
            fn(*args)

    def _safe_delete_file(self, path: str):
        try:
            if path and os.path.exists(path):
                os.remove(path)
        except Exception:
            pass

    def _generar_pdf_resumen(self, cliente: dict, stmt: dict, items: list, recs: list) -> str:
        cli = str((cliente or {}).get('nombre', '') or 'cliente').strip().replace(' ', '_')
        num = int((stmt or {}).get('num', 0) or 0)
        path = os.path.join(self._workspace, f'resumen_{cli}_{num}.pdf')
        payload = {
            'cliente': cliente,
            'stmt': stmt,
            'items': items,
            'recibos': recs,
        }
        with open(path, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
        return path


def _bind_app_class() -> None:
    if getattr(_RegressionApp, '_gv_backend_bound', False):
        return
    bind_data_backend_methods(_RegressionApp)
    _RegressionApp._gv_backend_bound = True



def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')



def _file_map(base_dir: str) -> dict[str, str]:
    mapping = {}
    for name in DEFAULT_COLLECTIONS:
        filename = _COLLECTION_FILENAMES.get(name, f'{name}.json')
        mapping[name] = os.path.join(base_dir, filename)
    return mapping



def _build_local_backend() -> tuple[Any, str, str]:
    tmpdir = tempfile.mkdtemp(prefix='gv_regression_tests_')
    config_path = os.path.join(tmpdir, 'data_backend_config.json')
    save_backend_config({'mode': 'local_json'}, path=config_path)
    backend = create_data_backend(config_path=config_path, file_map=_file_map(tmpdir))
    return backend, tmpdir, config_path



def _new_lab_app() -> tuple[_RegressionApp, str]:
    _bind_app_class()
    backend, tmpdir, _ = _build_local_backend()
    app = _RegressionApp(backend, tmpdir)
    _seed_lab_data(app)
    return app, tmpdir



def _new_live_app(backend=None) -> tuple[_RegressionApp, str]:
    _bind_app_class()
    workspace = tempfile.mkdtemp(prefix='gv_regression_live_')
    backend = backend or create_data_backend()
    app = _RegressionApp(backend, workspace)
    return app, workspace



def _seed_lab_data(app: _RegressionApp) -> None:
    productos = {
        '_meta': {'next_id': 1, 'next_codigo': 1},
        'items': [],
        'rubros': ['General'],
        'unidades': ['UNIDAD'],
    }
    payloads = {
        'listas': [],
        'productos': productos,
        'stock_movimientos': {'_meta': {'next_id': 1}, 'movs': []},
        'clientes': [
            {'id': 1, 'nombre': 'Cliente Contado', 'cuit': '20111111112', 'cond_iva': 'Consumidor Final'},
            {'id': 2, 'nombre': 'Cliente Cuenta Corriente', 'cuit': '20222222223', 'cond_iva': 'Consumidor Final'},
        ],
        'proveedores': {
            '_meta': {'next_doc': 1, 'next_pago': 1},
            'proveedores': [
                {'id': 1, 'nombre': 'Proveedor Uno', 'cuit': '30711111118'},
            ],
            'data': {},
        },
        'resumenes': {'_meta': {'next_stmt_num': 1, 'next_item_id': 1}, 'clientes': {}},
        'recibos': {'_meta': {'next_num': 1}, 'clientes': {}},
        'facturas': {'_meta': {'next_num': 1}, 'clientes': {}, 'consumidor_final': [], 'numeradores': {}},
        'caja': {'_meta': {'next_id': 1}, 'movs': []},
        'compras': {'_meta': {'next_id': 1, 'next_pedido': 1}, 'items': []},
    }
    app._repo_save_many(payloads)
    app._load_all()



def _test_entry(name: str, ok: bool, detail: str = '', *, category: str = 'laboratorio', status: str | None = None, extra: dict[str, Any] | None = None) -> dict[str, Any]:
    if status is None:
        status = 'ok' if ok else 'error'
    return {
        'name': name,
        'category': category,
        'ok': bool(ok),
        'status': status,
        'detail': str(detail or ''),
        'extra': dict(extra or {}),
    }



def _add_case(target: list[dict[str, Any]], name: str, func, *, category: str = 'laboratorio') -> None:
    try:
        res = func()
        if isinstance(res, dict):
            entry = {
                'name': name,
                'category': category,
                'ok': bool(res.get('ok', False)),
                'status': str(res.get('status') or ('ok' if res.get('ok') else 'error')),
                'detail': str(res.get('detail') or ''),
                'extra': dict(res.get('extra') or {}),
            }
        else:
            entry = _test_entry(name, bool(res), '', category=category)
    except Exception as exc:
        entry = _test_entry(name, False, f'{type(exc).__name__}: {exc}', category=category)
    target.append(entry)



def _lab_seed_compra(app: _RegressionApp, *, cantidad: float = 5.0, costo_unitario: float = 50.0) -> tuple[dict[str, Any], int]:
    compra = svc_compra_agregar(
        app,
        proveedor='Proveedor Uno',
        codigo='P-100',
        descripcion='Producto 100',
        cantidad=cantidad,
        fecha='16/03/2026',
        costo_unitario=costo_unitario,
    )
    producto = compra.get('producto') or {}
    producto_id = int(producto.get('id') or 0)
    return compra, producto_id



def _lab_seed_commercial_flow(app: _RegressionApp) -> dict[str, Any]:
    compra, producto_id = _lab_seed_compra(app)
    svc_compra_marcar_comprado(app, compra_id=int(compra['item']['id']), compra_con_iva=True, iva_pct=21.0)
    cliente_contado = next(c for c in app.clientes if c.get('nombre') == 'Cliente Contado')
    cliente_cc = next(c for c in app.clientes if c.get('nombre') == 'Cliente Cuenta Corriente')
    factura_contado = svc_factura_guardar(
        app,
        cli=cliente_contado,
        data={
            'fecha': '16/03/2026',
            'tipo': 'Factura C',
            'pto_vta': '1',
            'nro': '1',
            'cond_venta': 'Contado',
            'impactar_caja': True,
            'impactar_ctacte': False,
            'iva_pct': 21.0,
            'neto': 100.0,
            'iva': 21.0,
            'total': 121.0,
            'estado': 'AUTORIZADO',
            'items': [
                {'producto_id': producto_id, 'codigo': 'P-100', 'desc': 'Producto 100', 'qty': 1.0, 'unit': 100.0},
            ],
        },
        pdf_path=os.path.join(app._workspace, 'factura_contado.pdf'),
    )
    factura_cc = svc_factura_guardar(
        app,
        cli=cliente_cc,
        data={
            'fecha': '17/03/2026',
            'tipo': 'Factura C',
            'pto_vta': '1',
            'nro': '2',
            'cond_venta': 'Cuenta Corriente',
            'impactar_caja': False,
            'impactar_ctacte': True,
            'iva_pct': 21.0,
            'neto': 200.0,
            'iva': 42.0,
            'total': 242.0,
            'estado': 'AUTORIZADO',
            'items': [
                {'producto_id': producto_id, 'codigo': 'P-100', 'desc': 'Producto 100', 'qty': 2.0, 'unit': 100.0},
            ],
        },
        pdf_path=os.path.join(app._workspace, 'factura_ctacte.pdf'),
    )
    svc_stock_movimiento_guardar(
        app,
        producto_id=producto_id,
        tipo='AJUSTE',
        cantidad=10.0,
        fecha='17/03/2026',
        motivo='Conteo',
        obs='Ajuste de prueba',
    )
    return {
        'producto_id': producto_id,
        'factura_contado': factura_contado,
        'factura_cc': factura_cc,
    }



def _case_compra_autocrea_producto() -> dict[str, Any]:
    app, _ = _new_lab_app()
    compra, producto_id = _lab_seed_compra(app, cantidad=2.0, costo_unitario=50.0)
    ok = bool(compra.get('producto_auto_creado')) and producto_id > 0 and len(app.productos.get('items', []) or []) == 1
    detail = (
        f"compras={len(app.compras.get('items', []) or [])} | productos={len(app.productos.get('items', []) or [])} "
        f"| producto_id={producto_id}"
    )
    return _test_entry('Compra pendiente auto-crea producto faltante', ok, detail, extra={'compra': compra})



def _case_compra_comprado_idempotente() -> dict[str, Any]:
    app, _ = _new_lab_app()
    compra, _ = _lab_seed_compra(app, cantidad=2.0, costo_unitario=50.0)
    compra_id = int(compra['item']['id'])
    first = svc_compra_marcar_comprado(app, compra_id=compra_id, compra_con_iva=True, iva_pct=21.0)
    app.proveedores = list((app.provdb or {}).get('proveedores', []) or [])
    second = svc_compra_marcar_comprado(app, compra_id=compra_id, compra_con_iva=True, iva_pct=21.0)
    stock_rows = [m for m in (app.stock_movimientos.get('movs', []) or []) if str(m.get('origen_tipo', '')).upper() == 'COMPRA']
    prov_norm = '30711111118'
    prov_docs = list((((app.provdb or {}).get('data') or {}).get(prov_norm, {}) or {}).get('docs', []) or [])
    item = next((it for it in (app.compras.get('items', []) or []) if int(it.get('id') or 0) == compra_id), {})
    prov_monto = float(item.get('prov_monto', 0) or 0)
    ok = (
        len(stock_rows) == 1
        and len(prov_docs) == 1
        and str(item.get('estado', '')).upper() == 'COMPRADO'
        and abs(prov_monto - 121.0) < 0.0001
        and bool(first.get('ok'))
        and bool(second.get('ok'))
    )
    detail = f'stock_compra={len(stock_rows)} | docs_proveedor={len(prov_docs)} | monto_proveedor={prov_monto:.2f}'
    return _test_entry('Compra COMPRADO con IVA no duplica stock ni proveedor', ok, detail, extra={'first': first, 'second': second})



def _case_factura_contado_caja_stock() -> dict[str, Any]:
    app, _ = _new_lab_app()
    flow = _lab_seed_commercial_flow(app)
    factura = flow['factura_contado']
    caja_movs = list(app.caja.get('movs', []) or [])
    stock_fact = [m for m in (app.stock_movimientos.get('movs', []) or []) if str(m.get('origen_tipo', '')).upper() == 'FACTURA' and str(m.get('origen_id', '')).startswith('1:')]
    ok = bool(factura.get('venta', {}).get('caja_applied')) and len(caja_movs) == 1 and len(stock_fact) == 1
    detail = f'caja_movs={len(caja_movs)} | stock_factura={len(stock_fact)} | modo={factura.get("venta", {}).get("modo", "")}'
    return _test_entry('Factura contado impacta caja y stock', ok, detail, extra={'venta': factura.get('venta'), 'record': factura.get('record')})



def _case_factura_ctacte_sin_caja() -> dict[str, Any]:
    app, _ = _new_lab_app()
    flow = _lab_seed_commercial_flow(app)
    factura = flow['factura_cc']
    cuit = '20222222223'
    ctacte_obj = app._res_get_obj(cuit)
    items = list(ctacte_obj.get('items', []) or [])
    caja_movs = list(app.caja.get('movs', []) or [])
    ok = bool(factura.get('venta', {}).get('ctacte_applied')) and len(items) == 1 and len(caja_movs) == 1
    detail = f'ctacte_items={len(items)} | caja_movs={len(caja_movs)} | modo={factura.get("venta", {}).get("modo", "")}'
    return _test_entry('Factura cuenta corriente impacta cuenta corriente sin duplicar caja', ok, detail, extra={'venta': factura.get('venta'), 'item': items[0] if items else {}})



def _case_resumen_generar_eliminar() -> dict[str, Any]:
    app, _ = _new_lab_app()
    cuit = '20222222223'
    cliente = next(c for c in app.clientes if str(c.get('cuit', '')) == cuit)
    obj = app._res_get_obj(cuit)
    obj['items'].append({
        'id': 1,
        'orden': '',
        'factura': 'MANUAL-001',
        'fecha': '16/03/2026',
        'monto': 100.0,
        'iva_pct': 21.0,
        'paid': False,
        'stmt_num': None,
        'linked_recibo': None,
    })
    app.resumenes.setdefault('_meta', {})['next_item_id'] = 2
    recs = app._rec_list(cuit)
    recs.append({
        'numero': 1,
        'fecha': '16/03/2026',
        'monto_total': 30.0,
        'forma': 'Transferencia',
        'applied_stmt': None,
        'items': [],
        'pdf_path': '',
        'observaciones': '',
    })
    app.recibos.setdefault('_meta', {})['next_num'] = 2
    app._repo_save_many({'resumenes': app.resumenes, 'recibos': app.recibos})
    gen = svc_resumen_generar(app, sel_norm=cuit, cliente=cliente, fecha='17/03/2026', iva_pct=21.0)
    stmt_num = int(gen.get('stmt', {}).get('num', 0) or 0)
    del_res = svc_resumen_eliminar(app, sel_norm=cuit, stmt_num=stmt_num)
    obj2 = app._res_get_obj(cuit)
    recs2 = app._rec_list(cuit)
    ok = stmt_num > 0 and not obj2.get('stmts') and not obj2.get('items') and str((recs2[0] if recs2 else {}).get('applied_stmt', '')) == 'RECIBO'
    detail = f'stmt={stmt_num} | stmts_restantes={len(obj2.get("stmts", []) or [])} | items_restantes={len(obj2.get("items", []) or [])}'
    return _test_entry('Resumen generar/eliminar recompone recibos e items', ok, detail, extra={'generado': gen, 'eliminado': del_res})



def _case_reportes_smoke_laboratorio() -> dict[str, Any]:
    app, _ = _new_lab_app()
    flow = _lab_seed_commercial_flow(app)
    producto_id = int(flow['producto_id'])
    valorizado = productos_resumen_valorizacion(app)
    alertas = productos_alertas_stock(app, dias_sin_movimiento=0)
    movimientos = stock_reporte_movimientos(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', producto_id=producto_id)
    diferencias = stock_reporte_diferencias(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', producto_id=producto_id)
    costo_periodo = stock_reporte_costo_periodo(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', producto_id=producto_id)
    compras_prov = compras_reporte_por_proveedor(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026')
    compras_per = compras_reporte_por_periodo(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', tipo='Mensual')
    compras_rubro = compras_reporte_por_rubro(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026')
    caja_res = caja_resumen_operativo(app)
    caja_per = caja_reporte_por_periodo(app, tipo='Mensual')
    ger_prod = stock_costos_gerenciales_producto(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', rubro='', estado='todos')
    ger_rubro = stock_costos_gerenciales_rubro(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', rubro='', estado='todos')
    ger_var = stock_costos_variacion(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', rubro='', estado='todos')
    ger_res = stock_costos_resumen_ejecutivo(app, fecha_desde='01/03/2026', fecha_hasta='31/03/2026', rubro='', estado='todos')
    ok = (
        len(valorizado.get('rows', []) or []) >= 1
        and len(movimientos.get('rows', []) or []) >= 3
        and len(diferencias.get('rows', []) or []) >= 1
        and len(costo_periodo.get('rows', []) or []) >= 1
        and len(compras_prov.get('rows', []) or []) >= 1
        and len(compras_per.get('rows', []) or []) >= 1
        and len(compras_rubro.get('rows', []) or []) >= 1
        and len(caja_res.get('rows', []) or []) >= 1
        and len(caja_per.get('rows', []) or []) >= 1
        and len(ger_prod.get('rows', []) or []) >= 1
        and len(ger_rubro.get('rows', []) or []) >= 1
        and len(ger_var.get('rows', []) or []) >= 1
        and isinstance(ger_res.get('resumen', {}), dict)
        and isinstance(alertas, dict)
    )
    detail = (
        f"movs={len(movimientos.get('rows', []) or [])} | difs={len(diferencias.get('rows', []) or [])} | "
        f"compras={len(compras_prov.get('rows', []) or [])} | caja={len(caja_res.get('rows', []) or [])} | gerencial={len(ger_prod.get('rows', []) or [])}"
    )
    return _test_entry('Reportes y métricas clave ejecutan sin regresión en laboratorio', ok, detail)



def _case_duplicado_factura_detectado() -> dict[str, Any]:
    app, _ = _new_lab_app()
    compra, producto_id = _lab_seed_compra(app, cantidad=3.0, costo_unitario=40.0)
    svc_compra_marcar_comprado(app, compra_id=int(compra['item']['id']), compra_con_iva=False, iva_pct=0.0)
    cliente = next(c for c in app.clientes if c.get('nombre') == 'Cliente Contado')
    data = {
        'fecha': '16/03/2026',
        'tipo': 'Factura C',
        'pto_vta': '2',
        'nro': '15',
        'cond_venta': 'Contado',
        'impactar_caja': True,
        'impactar_ctacte': False,
        'iva_pct': 21.0,
        'neto': 80.0,
        'iva': 16.8,
        'total': 96.8,
        'estado': 'AUTORIZADO',
        'items': [
            {'producto_id': producto_id, 'codigo': 'P-100', 'desc': 'Producto 100', 'qty': 1.0, 'unit': 80.0},
        ],
    }
    svc_factura_guardar(app, cli=cliente, data=copy.deepcopy(data), pdf_path=os.path.join(app._workspace, 'dup_1.pdf'))
    raised = False
    msg = ''
    try:
        svc_factura_guardar(app, cli=cliente, data=copy.deepcopy(data), pdf_path=os.path.join(app._workspace, 'dup_2.pdf'))
    except Exception as exc:
        raised = True
        msg = f'{type(exc).__name__}: {exc}'
    ok = raised and 'mismo tipo, punto de venta y número' in msg.lower()
    detail = 'Duplicado rechazado correctamente' if ok else (msg or 'No rechazó duplicado')
    return _test_entry('Numeración duplicada de factura se rechaza', ok, detail)



def _case_live_smoke(app) -> dict[str, Any]:
    valorizado = productos_resumen_valorizacion(app)
    alertas = productos_alertas_stock(app)
    movimientos = stock_reporte_movimientos(app)
    compras = compras_reporte_por_proveedor(app)
    caja = caja_resumen_operativo(app)
    ger = stock_costos_resumen_ejecutivo(app, estado='todos')
    ok = all(isinstance(x, dict) for x in (valorizado, alertas, movimientos, compras, caja, ger))
    detail = (
        f"productos={len(valorizado.get('rows', []) or [])} | movs={len(movimientos.get('rows', []) or [])} | "
        f"compras={len(compras.get('rows', []) or [])} | caja={len(caja.get('rows', []) or [])}"
    )
    return _test_entry('Entorno real: smoke de reportes y métricas sin escritura', ok, detail, category='entorno_real')



def run_regression_tests(app=None, backend=None, *, include_live: bool = True) -> dict[str, Any]:
    tests: list[dict[str, Any]] = []
    artifacts: dict[str, Any] = {}

    _add_case(tests, 'Compra pendiente auto-crea producto faltante', _case_compra_autocrea_producto)
    _add_case(tests, 'Compra COMPRADO con IVA no duplica stock ni proveedor', _case_compra_comprado_idempotente)
    _add_case(tests, 'Factura contado impacta caja y stock', _case_factura_contado_caja_stock)
    _add_case(tests, 'Factura cuenta corriente impacta cuenta corriente sin duplicar caja', _case_factura_ctacte_sin_caja)
    _add_case(tests, 'Resumen generar/eliminar recompone recibos e items', _case_resumen_generar_eliminar)
    _add_case(tests, 'Reportes y métricas clave ejecutan sin regresión en laboratorio', _case_reportes_smoke_laboratorio)
    _add_case(tests, 'Numeración duplicada de factura se rechaza', _case_duplicado_factura_detectado)

    if include_live:
        live_app = app
        workspace = ''
        if live_app is None:
            try:
                live_app, workspace = _new_live_app(backend=backend)
            except Exception as exc:
                tests.append(_test_entry('Entorno real: inicialización', False, f'{type(exc).__name__}: {exc}', category='entorno_real'))
                live_app = None
            if workspace:
                artifacts['live_workspace'] = workspace
        if live_app is not None:
            _add_case(tests, 'Entorno real: smoke de reportes y métricas sin escritura', lambda: _case_live_smoke(live_app), category='entorno_real')

    total = len(tests)
    passed = len([t for t in tests if t.get('status') == 'ok'])
    warnings = len([t for t in tests if t.get('status') == 'warning'])
    failed = len([t for t in tests if t.get('status') == 'error'])
    return {
        'generated_at': _now_iso(),
        'ok': failed == 0,
        'summary': {
            'total': total,
            'passed': passed,
            'warnings': warnings,
            'failed': failed,
        },
        'tests': tests,
        'artifacts': artifacts,
    }



def format_regression_tests_report(data: dict[str, Any]) -> str:
    data = dict(data or {})
    summary = data.get('summary') or {}
    lines = [
        'PRUEBAS DE REGRESIÓN',
        '=' * 40,
        f"Generado: {data.get('generated_at', '')}",
        f"Resultado general: {'OK' if data.get('ok') else 'CON ERRORES'}",
        f"Total: {summary.get('total', 0)} | OK: {summary.get('passed', 0)} | Advertencias: {summary.get('warnings', 0)} | Errores: {summary.get('failed', 0)}",
        '',
    ]
    labels = {
        'laboratorio': 'LABORATORIO DE REGRESIÓN',
        'entorno_real': 'ENTORNO REAL (SOLO LECTURA)',
    }
    current = None
    for row in data.get('tests', []) or []:
        category = str(row.get('category') or 'otros')
        if category != current:
            if current is not None:
                lines.append('')
            lines.extend([labels.get(category, category.upper()), '-' * 40])
            current = category
        status = str(row.get('status') or ('ok' if row.get('ok') else 'error')).lower()
        tag = {'ok': 'OK', 'warning': 'ADVERTENCIA', 'error': 'ERROR'}.get(status, status.upper())
        lines.append(f"[{tag}] {row.get('name', '')}")
        detail = str(row.get('detail') or '').strip()
        if detail:
            lines.append(f'    {detail}')
    artifacts = {k: v for k, v in (data.get('artifacts') or {}).items() if v}
    if artifacts:
        lines.extend(['', 'ARTIFACTOS', '-' * 40])
        for key, value in artifacts.items():
            lines.append(f'- {key}: {value}')
    return '\n'.join(lines).strip() + '\n'



def export_regression_tests_bundle(app=None, backend=None, output_dir: str | None = None, *, include_live: bool = True) -> dict[str, Any]:
    output_dir = output_dir or REPORTES_TESTS_DIR
    os.makedirs(output_dir, exist_ok=True)
    data = run_regression_tests(app=app, backend=backend, include_live=include_live)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    txt_path = os.path.join(output_dir, f'pruebas_regresion_{stamp}.txt')
    json_path = os.path.join(output_dir, f'pruebas_regresion_{stamp}.json')
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write(format_regression_tests_report(data))
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    return {
        'data': data,
        'txt_path': txt_path,
        'json_path': json_path,
        'output_dir': output_dir,
    }
