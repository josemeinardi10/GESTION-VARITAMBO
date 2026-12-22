# -*- coding: utf-8 -*-
"""Pruebas del PASO 53: el tipo de precio base elegido queda como preferencia de cada lista.

Simula el problema real: al abrir el programa cada lista arranca en G1 (valor guardado/por defecto) y la persona
tiene que volver a elegir el tipo de precio. Usa una aplicación simulada (no abre ventanas).
Uso:  python ejecutar_pruebas_precio_base.py
"""
from __future__ import annotations

import copy
import os
import sys
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gv_core_listas_precio_pref as pp  # noqa: E402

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


def base():
    pp.BASE_DIR = tempfile.mkdtemp(prefix='gv_pref_')


def listas_iniciales():
    """Así llegan las listas al abrir el programa: todas en G1."""
    def mk(nombre, keys):
        return {'nombre': nombre, 'moneda': 'AR$', 'price_keys': list(keys), 'selected_key': 'G1',
                'rows': [{'codigo': 'A', 'descripcion': 'a', 'prices': {k: 10 + i for i, k in enumerate(keys)}}]}
    return [mk('Lista Agro', ['G5', 'G3', 'G1']), mk('Lista Repuestos', ['G5', 'G3', 'G1', 'PRECIO']),
            {**mk('Lista Dolar', ['ARS', 'USD']), 'selected_key': 'ARS'}]


class _Var:
    def __init__(self, v=''):
        self.v = v

    def get(self):
        return self.v

    def set(self, v):
        self.v = v


class AppSim:
    """Reproduce las partes de GestorApp que toca el PASO 53, con el mismo orden de llamadas que el real."""
    def __init__(self, listas, usuario='admin'):
        self.listas = listas
        self.idx = 0
        self.price_key_var = _Var()
        self.usuario_actual = {'usuario': usuario}
        self.vistos = []          # selected_key visto por el dibujado de cada lista
        self.guardados = 0

    def _listas_current_index(self):
        return self.idx

    def _render_listas_tabs(self):
        self.vistos.append([l['selected_key'] for l in self.listas])

    def _listas_on_change_tab(self):
        self.price_key_var.set(self.listas[self.idx]['selected_key'])

    def _listas_set_price_key(self):                  # igual al real: toma el combo y lo deja en la lista
        self.listas[self.idx]['selected_key'] = self.price_key_var.get()
        self.guardados += 1
        self._listas_render_actual()

    def _listas_render_actual(self):
        pass

    def _listas_set_moneda(self):                     # igual al real: cambia la columna y vuelve a dibujar
        lst = self.listas[self.idx]
        nueva = 'USD' if lst['moneda'] == 'AR$' else 'ARS'
        lst['moneda'] = 'U$D' if nueva == 'USD' else 'AR$'
        lst['selected_key'] = nueva
        self.price_key_var.set(nueva)
        self._render_listas_tabs()                    # el real redibuja las pestañas
        self._listas_on_change_tab()

    def _listas_renombrar(self):
        self.listas[self.idx]['nombre'] = self.nuevo_nombre

    def elegir(self, idx, key):
        self.idx = idx
        self.price_key_var.set(key)
        self._listas_set_price_key()


class AppSimConPref(AppSim):
    pass


pp.bind_listas_precio_pref_methods(AppSimConPref)


@caso('Cada lista recuerda SU tipo de precio al "reabrir el programa" (antes volvían todas a G1)')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(0, 'G5')                       # Lista Agro -> G5
    a.elegir(1, 'PRECIO')                   # Lista Repuestos -> PRECIO
    # Se cierra y se vuelve a abrir: las listas llegan otra vez todas en G1 (como en tu instalación)
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    assert [l['selected_key'] for l in b.listas] == ['G5', 'PRECIO', 'ARS'], [l['selected_key'] for l in b.listas]
    b.idx = 0
    b._listas_on_change_tab()
    assert b.price_key_var.get() == 'G5'
    b.idx = 1
    b._listas_on_change_tab()
    assert b.price_key_var.get() == 'PRECIO'


@caso('Se aplica ANTES de dibujar: el dibujado ya ve la columna correcta')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(0, 'G3')
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    assert b.vistos[-1][0] == 'G3'


@caso('Una lista sin la columna preferida queda como está; las demás listas no se mezclan')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(1, 'PRECIO')                   # solo Repuestos tiene PRECIO
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    assert b.listas[0]['selected_key'] == 'G1' and b.listas[1]['selected_key'] == 'PRECIO'
    # si la columna desaparece de la lista, se respeta lo que la lista tenga
    c = AppSimConPref(listas_iniciales())
    c.listas[1]['price_keys'] = ['G5', 'G3', 'G1']
    c.listas[1]['rows'][0]['prices'].pop('PRECIO')
    c._render_listas_tabs()
    assert c.listas[1]['selected_key'] == 'G1'


@caso('Solo cambia cuando lo elegís vos: abrir, dibujar o cambiar de lista NO escriben ni modifican la preferencia')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(0, 'G5')
    ruta = pp._ruta()
    antes = open(ruta, encoding='utf-8').read()
    mtime = os.path.getmtime(ruta)
    for _ in range(5):
        b = AppSimConPref(listas_iniciales())
        b._render_listas_tabs()
        b.idx = 0
        b._listas_on_change_tab()
        b.idx = 1
        b._listas_on_change_tab()
    assert open(ruta, encoding='utf-8').read() == antes and os.path.getmtime(ruta) == mtime
    b.elegir(0, 'G3')                                          # sí cambia al elegir otra
    assert pp.cargar_preferencias(pp._clave(b))['lista agro'] == 'G3'


@caso('Aplicar no guarda las listas ni dispara guardados (solo fija la columna en memoria)')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(0, 'G5')
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    b._listas_on_change_tab()
    assert b.guardados == 0


@caso('Cambiar la moneda ajusta la columna a propósito y eso queda como preferencia (la vieja no lo pisa)')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(2, 'ARS')                         # ya había una preferencia guardada para esta lista (ARS)
    a._listas_set_moneda()                     # -> U$D, columna USD: la preferencia vieja NO debe pisarlo
    assert a.listas[2]['selected_key'] == 'USD' and a.price_key_var.get() == 'USD'
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    assert b.listas[2]['selected_key'] == 'USD'


@caso('Renombrar una lista: la preferencia la acompaña')
def _():
    base()
    a = AppSimConPref(listas_iniciales())
    a.elegir(0, 'G5')
    a.nuevo_nombre = 'Agro 2026'
    a._listas_renombrar()
    lis = listas_iniciales()
    lis[0]['nombre'] = 'Agro 2026'
    b = AppSimConPref(lis)
    b._render_listas_tabs()
    assert b.listas[0]['selected_key'] == 'G5'
    assert 'lista agro' not in pp.cargar_preferencias(pp._clave(b))


@caso('Cada usuario/PC tiene sus preferencias; mayúsculas y espacios del nombre no importan')
def _():
    base()
    a = AppSimConPref(listas_iniciales(), usuario='ana')
    a.elegir(0, 'G5')
    otro = AppSimConPref(listas_iniciales(), usuario='luis')
    otro._render_listas_tabs()
    assert otro.listas[0]['selected_key'] == 'G1'
    lis = listas_iniciales()
    lis[0]['nombre'] = '  LISTA agro '
    lis[0]['price_keys'] = ['g5', 'g3', 'g1']
    lis[0]['rows'][0]['prices'] = {'g5': 1, 'g3': 2, 'g1': 3}
    again = AppSimConPref(lis, usuario='ana')
    again._render_listas_tabs()
    assert again.listas[0]['selected_key'] == 'g5'


@caso('Archivo ilegible o inexistente: no rompe nada ni cambia las listas')
def _():
    base()
    open(pp._ruta(), 'w').write('{ roto')
    b = AppSimConPref(listas_iniciales())
    b._render_listas_tabs()
    b._listas_on_change_tab()
    assert [l['selected_key'] for l in b.listas] == ['G1', 'G1', 'ARS']
    b.elegir(0, 'G5')                                          # y se puede volver a guardar
    assert pp.cargar_preferencias(pp._clave(b)).get('lista agro') == 'G5'


@caso('El enganche es idempotente (no envuelve dos veces) y tolera métodos inexistentes')
def _():
    class C:
        def _render_listas_tabs(self):
            self.n = getattr(self, 'n', 0) + 1
    pp.bind_listas_precio_pref_methods(C)
    f1 = C._render_listas_tabs
    pp.bind_listas_precio_pref_methods(C)
    assert C._render_listas_tabs is f1
    base()
    c = C()
    c.listas = []
    c._render_listas_tabs()
    assert c.n == 1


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
