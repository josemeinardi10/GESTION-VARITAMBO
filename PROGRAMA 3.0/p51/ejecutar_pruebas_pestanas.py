# -*- coding: utf-8 -*-
"""Pruebas del PASO 51: pestañas reordenables y atajos. Usa un Notebook simulado (no abre ventanas).

Uso:  python ejecutar_pruebas_pestanas.py
"""
from __future__ import annotations

import os
import sys
import tempfile
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gv_core_tabs_orden as g  # noqa: E402

ANCHO = 100  # ancho simulado de cada pestaña en pixeles


class Ev:
    def __init__(self, x=0, y=10, widget=None):
        self.x, self.y, self.x_root, self.y_root, self.widget = x, y, x, y, widget


class FakeNotebook:
    def __init__(self, nombres, estados=None):
        self._tabs = [{'id': f'.nb.t{i}', 'text': n, 'state': (estados or {}).get(n, 'normal')} for i, n in enumerate(nombres)]
        self._sel = self._tabs[0]['id']
        self.binds = {}
        self.cursor = ''

    def tabs(self):
        return [t['id'] for t in self._tabs]

    def _get(self, tid):
        return next(t for t in self._tabs if t['id'] == tid)

    def tab(self, tid, opt):
        return self._get(tid)[opt]

    def index(self, spec):
        x = int(spec.split(',')[0][1:])
        i = x // ANCHO
        if x < 0 or i >= len(self._tabs):
            raise RuntimeError('no tab')
        return i

    def insert(self, pos, tid):
        self.inserts = getattr(self, 'inserts', 0) + 1
        t = self._get(tid)
        self._tabs.remove(t)
        self._tabs.insert(pos, t)

    def select(self, tid=None):
        if tid is None:
            return self._sel
        self._sel = tid

    def bind(self, seq, fn, add=None):
        self.binds[seq] = fn

    def configure(self, **kw):
        self.cursor = kw.get('cursor', self.cursor)

    def nombres(self):
        return [t['text'] for t in self._tabs]

    def agregar(self, nombre, pos=None):
        """Simula que el programa crea una pestaña unos segundos después de abrirse."""
        t = {'id': f'.nb.t{len(self._tabs) + 100}', 'text': nombre, 'state': 'normal'}
        self._tabs.insert(len(self._tabs) if pos is None else pos, t)


class FakeApp:
    def __init__(self, nombres, estados=None, usuario='admin'):
        self.notebook = FakeNotebook(nombres, estados)
        self.usuario_actual = {'usuario': usuario}
        self.grab = None
        self.keys = {}
        self.afters = []

    def grab_current(self):
        return self.grab

    def winfo_toplevel(self):
        return self

    def bind_all(self, seq, fn):
        self.keys[seq] = fn

    def after(self, ms, fn):
        self.afters.append((ms, fn))


NOMBRES = ['Listas', 'Ventas', 'Clientes', 'Compras', 'Caja']
RES = []


def correr_vigilancia(app, vueltas=3):
    """Ejecuta las revisiones programadas con after() (el programa las hace solo cada ~0,7 s)."""
    for _ in range(vueltas):
        pend, app.afters = list(app.afters), []
        for _ms, fn in pend:
            fn()



def caso(nombre):
    def deco(fn):
        try:
            fn()
            RES.append((nombre, True, ''))
        except Exception as exc:
            RES.append((nombre, False, f'{type(exc).__name__}: {exc}\n{traceback.format_exc(limit=3)}'))
        return fn
    return deco


def tmp_base():
    g.BASE_DIR = tempfile.mkdtemp(prefix='gv_tabs_')


def arrastrar(app, desde_x, pasos_x, y=10):
    nb = app.notebook
    nb.binds['<ButtonPress-1>'](Ev(desde_x, y))
    for x in pasos_x:
        nb.binds['<B1-Motion>'](Ev(x, y))
    nb.binds['<ButtonRelease-1>'](Ev(pasos_x[-1] if pasos_x else desde_x, y))


@caso('calcular_orden_deseado: respeta lo guardado, ignora pestañas que ya no existen y deja las nuevas al final')
def _():
    assert g.calcular_orden_deseado(NOMBRES, ['Caja', 'Ventas']) == ['Caja', 'Ventas', 'Listas', 'Clientes', 'Compras']
    assert g.calcular_orden_deseado(NOMBRES, ['Fantasma', 'Compras', 'Listas']) == ['Compras', 'Listas', 'Ventas', 'Clientes', 'Caja']
    assert g.calcular_orden_deseado(NOMBRES, []) == NOMBRES
    assert g.calcular_orden_deseado(NOMBRES, NOMBRES[::-1]) == NOMBRES[::-1]


@caso('siguiente_indice: avanza, retrocede, da la vuelta y saltea pestañas ocultas/deshabilitadas')
def _():
    assert g.siguiente_indice(0, 5, +1) == 1 and g.siguiente_indice(4, 5, +1) == 0
    assert g.siguiente_indice(0, 5, -1) == 4 and g.siguiente_indice(3, 5, -1) == 2
    hab = [True, False, False, True, True]
    assert g.siguiente_indice(0, 5, +1, hab) == 3 and g.siguiente_indice(3, 5, -1, hab) == 0
    assert g.siguiente_indice(0, 1, +1) == 0 and g.siguiente_indice(2, 3, +1, [False, False, True]) == 2


@caso('Guardar/cargar/borrar el orden (por usuario y equipo, escritura atómica)')
def _():
    tmp_base()
    k1, k2 = g.clave_orden('Admin', 'PC1'), g.clave_orden('Ana', 'PC1')
    assert g.cargar_orden(k1) == []
    assert g.guardar_orden(k1, ['Caja', 'Ventas']) and g.guardar_orden(k2, ['Listas'])
    assert g.cargar_orden(k1) == ['Caja', 'Ventas'] and g.cargar_orden(k2) == ['Listas']
    assert g.guardar_orden(k1, None) and g.cargar_orden(k1) == [] and g.cargar_orden(k2) == ['Listas']
    open(g._ruta_archivo(), 'w').write('{ roto')          # archivo corrupto: no debe romper
    assert g.cargar_orden(k2) == []


@caso('Arrastrar una pestaña la mueve, guarda el orden y mantiene la selección')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    arrastrar(app, 150, [160, 260, 360])         # "Ventas" (índice 1) hacia la derecha, pasa 2 lugares
    assert app.notebook.nombres() == ['Listas', 'Clientes', 'Compras', 'Ventas', 'Caja'], app.notebook.nombres()
    assert g.cargar_orden(g.clave_de_app(app)) == app.notebook.nombres()
    assert app.notebook.cursor == ''
    arrastrar(app, 350, [340, 240, 140, 40])     # "Ventas" (índice 3) hasta el principio
    assert app.notebook.nombres()[0] == 'Ventas'


@caso('Arrastrar más allá del borde derecho manda la pestaña al final')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    arrastrar(app, 50, [60, 700])
    assert app.notebook.nombres()[-1] == 'Listas'


@caso('Un clic simple (o un movimiento mínimo) NO reordena ni escribe archivos')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    arrastrar(app, 150, [152])
    arrastrar(app, 150, [])
    assert app.notebook.nombres() == NOMBRES and not os.path.exists(g._ruta_archivo())
    app.notebook.binds['<ButtonPress-1>'](Ev(9999, 10))      # clic fuera de las pestañas
    app.notebook.binds['<B1-Motion>'](Ev(10000, 10))
    app.notebook.binds['<ButtonRelease-1>'](Ev(10000, 10))
    assert app.notebook.nombres() == NOMBRES


@caso('Arrastrar sin rebote: moverse hacia un lado nunca devuelve la pestaña al lado contrario')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    nb = app.notebook
    nb.binds['<ButtonPress-1>'](Ev(50, 10))
    nb.binds['<B1-Motion>'](Ev(60, 10))
    nb.binds['<B1-Motion>'](Ev(120, 10))     # hacia la derecha
    despues = nb.nombres()[:]
    nb.binds['<B1-Motion>'](Ev(121, 10))     # sigue a la derecha apenas: la pestaña bajo el mouse es otra
    assert nb.nombres().index('Listas') >= despues.index('Listas')
    nb.binds['<ButtonRelease-1>'](Ev(121, 10))


@caso('Fuera de la barra de pestañas (mucho más arriba/abajo) el arrastre no mueve nada')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    arrastrar(app, 150, [160, 360], y=10)
    base = app.notebook.nombres()[:]
    nb = app.notebook
    nb.binds['<ButtonPress-1>'](Ev(50, 10))
    nb.binds['<B1-Motion>'](Ev(70, 10))
    nb.binds['<B1-Motion>'](Ev(450, 400))
    nb.binds['<ButtonRelease-1>'](Ev(450, 400))
    assert nb.nombres() == base


@caso('Al abrir el programa se restaura el orden guardado (y las pestañas nuevas quedan al final)')
def _():
    tmp_base()
    a1 = FakeApp(NOMBRES)
    g.instalar(a1)
    arrastrar(a1, 450, [440, 340, 240, 140, 40])         # "Caja" al principio
    guardado = a1.notebook.nombres()
    a2 = FakeApp(NOMBRES + ['Historial'])                # nueva sesión con una pestaña nueva
    g.instalar(a2)
    assert a2.notebook.nombres() == guardado + ['Historial'], a2.notebook.nombres()
    # otro usuario no se ve afectado
    a3 = FakeApp(NOMBRES, usuario='ana')
    g.instalar(a3)
    assert a3.notebook.nombres() == NOMBRES


@caso('Si el usuario ya movió pestañas, las restauraciones diferidas no le pisan el orden')
def _():
    tmp_base()
    g.guardar_orden(g.clave_orden('admin', g.socket.gethostname()), ['Caja'])
    app = FakeApp(NOMBRES)
    g.instalar(app)
    assert app.notebook.nombres()[0] == 'Caja'
    arrastrar(app, 450, [440, 340, 240, 140, 40])        # ya está primero; arrastra otra
    g.mover_pestana(app, app.notebook.tabs()[3], -1)
    manual = app.notebook.nombres()[:]
    correr_vigilancia(app, vueltas=3)
    assert app.notebook.nombres() == manual


@caso('Menú: mover a izquierda/derecha y restablecer el orden original')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    tid = app.notebook.tabs()[2]
    assert g.mover_pestana(app, tid, -1) and app.notebook.nombres()[1] == 'Clientes'
    assert not g.mover_pestana(app, app.notebook.tabs()[0], -1)          # ya está primera
    assert g.cargar_orden(g.clave_de_app(app))
    assert g.restablecer_orden(app) and app.notebook.nombres() == NOMBRES
    assert g.cargar_orden(g.clave_de_app(app)) == []


@caso('Atajos: Ctrl+Tab / Ctrl+Shift+Tab / Ctrl+AvPág / Ctrl+RePág cambian de pestaña con vuelta y saltean ocultas')
def _():
    tmp_base()
    app = FakeApp(NOMBRES, estados={'Clientes': 'hidden'})
    g.instalar(app)
    for seq in ('<Control-Tab>', '<Control-Shift-Tab>', '<Control-Next>', '<Control-Prior>'):
        assert seq in app.keys, seq
    nb = app.notebook
    ev = Ev(widget=app)
    assert app.keys['<Control-Tab>'](ev) == 'break' and nb.select() == nb.tabs()[1]       # Listas -> Ventas
    app.keys['<Control-Tab>'](ev)
    assert nb.select() == nb.tabs()[3]                                                     # saltea Clientes (oculta)
    app.keys['<Control-Shift-Tab>'](ev)
    assert nb.select() == nb.tabs()[1]
    app.keys['<Control-Prior>'](ev)
    assert nb.select() == nb.tabs()[0]
    app.keys['<Control-Prior>'](ev)
    assert nb.select() == nb.tabs()[4]                                                     # vuelta al final
    app.keys['<Control-Next>'](ev)
    assert nb.select() == nb.tabs()[0]


@caso('Atajos: se ignoran si hay un diálogo modal abierto o el evento viene de otra ventana')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    nb = app.notebook
    inicio = nb.select()
    app.grab = object()
    assert app.keys['<Control-Tab>'](Ev(widget=app)) is None and nb.select() == inicio
    app.grab = None

    class Otra:
        def winfo_toplevel(self):
            return object()
    assert app.keys['<Control-Tab>'](Ev(widget=Otra())) is None and nb.select() == inicio


@caso('El bind a GestorApp envuelve __init__ una sola vez y programa la instalación')
def _():
    class Base:
        def __init__(self):
            self.listo = True
            self.programado = []

        def after(self, ms, fn):
            self.programado.append(ms)
    g.bind_tabs_orden_methods(Base)
    g.bind_tabs_orden_methods(Base)
    b = Base()
    assert b.listo and b.programado == [400]


@caso('fusionar_orden: conserva la posición de pestañas que todavía no existen')
def _():
    previo = ['Caja', 'Productos', 'Ventas', 'Listas', 'Clientes']
    assert g.fusionar_orden(['Caja', 'Ventas', 'Listas', 'Clientes'], previo) == previo
    assert g.fusionar_orden(['Ventas', 'Caja', 'Clientes', 'Listas'], previo) == ['Ventas', 'Caja', 'Productos', 'Clientes', 'Listas']
    assert g.fusionar_orden(['A', 'B'], []) == ['A', 'B']
    assert g.fusionar_orden(['A'], ['X', 'Y', 'A']) == ['X', 'Y', 'A']
    assert g.fusionar_orden(['Ventas'], ['Caja', 'Ventas']) == ['Caja', 'Ventas']


@caso('Pestañas que el programa crea TARDE (después de abrir) quedan en su lugar guardado, no al final ni en el medio')
def _():
    tmp_base()
    clave = g.clave_orden('admin', g.socket.gethostname())
    g.guardar_orden(clave, ['Caja', 'Ventas', 'Listas', 'Clientes', 'Productos'])    # el usuario dejó Productos al final
    app = FakeApp(['Listas', 'Clientes', 'Ventas', 'Caja'])             # Productos todavía no existe
    g.instalar(app)
    assert app.notebook.nombres() == ['Caja', 'Ventas', 'Listas', 'Clientes']
    correr_vigilancia(app, vueltas=10)                                  # pasan los primeros segundos sin que aparezca nada
    app.notebook.agregar('Productos', pos=1)                            # recién ahora el programa la crea y la inserta en el lugar 2
    assert app.notebook.nombres() == ['Caja', 'Productos', 'Ventas', 'Listas', 'Clientes']
    correr_vigilancia(app)
    assert app.notebook.nombres() == ['Caja', 'Ventas', 'Listas', 'Clientes', 'Productos'], app.notebook.nombres()
    app.notebook.agregar('Compras')                                     # otra, mucho más tarde y sin orden guardado
    correr_vigilancia(app)
    assert app.notebook.nombres() == ['Caja', 'Ventas', 'Listas', 'Clientes', 'Productos', 'Compras']


@caso('Arrastrar mientras faltan pestañas NO borra el lugar guardado de las que aparecen después')
def _():
    tmp_base()
    clave = g.clave_orden('admin', g.socket.gethostname())
    g.guardar_orden(clave, ['Caja', 'Productos', 'Ventas', 'Listas', 'Clientes'])
    app = FakeApp(['Listas', 'Clientes', 'Ventas', 'Caja'])
    g.instalar(app)                                                      # queda Caja, Ventas, Listas, Clientes
    arrastrar(app, 250, [255, 300, 20])                                  # el usuario lleva "Listas" al principio
    assert app.notebook.nombres() == ['Listas', 'Caja', 'Ventas', 'Clientes'], app.notebook.nombres()
    assert g.cargar_orden(clave) == ['Listas', 'Caja', 'Productos', 'Ventas', 'Clientes']      # Productos conserva su lugar
    correr_vigilancia(app, vueltas=10)
    app.notebook.agregar('Productos', pos=1)
    correr_vigilancia(app)
    assert app.notebook.nombres() == ['Listas', 'Caja', 'Productos', 'Ventas', 'Clientes'], app.notebook.nombres()


@caso('Si el usuario se identifica DESPUÉS de abrir, se aplica su orden guardado')
def _():
    tmp_base()
    g.guardar_orden(g.clave_orden('ana', g.socket.gethostname()), ['Caja', 'Ventas', 'Listas', 'Clientes', 'Compras'])
    app = FakeApp(NOMBRES, usuario='')
    app.usuario_actual = {}                                              # todavía sin sesión
    g.instalar(app)
    assert app.notebook.nombres() == NOMBRES
    correr_vigilancia(app, vueltas=10)                                  # pasan los primeros segundos
    app.usuario_actual = {'usuario': 'ana'}                              # termina el inicio de sesión
    correr_vigilancia(app)
    assert app.notebook.nombres() == ['Caja', 'Ventas', 'Listas', 'Clientes', 'Compras']


@caso('Un clic con la mano algo movida (hasta 14 px) NO mueve la pestaña; un arrastre intencional (15 px o más) sí')
def _():
    tmp_base()
    app = FakeApp(NOMBRES)
    g.instalar(app)
    arrastrar(app, 195, [205, 209])                    # presiona al borde de la pestaña y se corre 14 px: cruza al vecino, pero es un clic
    assert app.notebook.nombres() == NOMBRES and not os.path.exists(g._ruta_archivo())
    arrastrar(app, 195, [215, 230])
    assert app.notebook.nombres() != NOMBRES


@caso('La vigilancia es idempotente (sin cambios no mueve nada), se reprograma sola y no mueve mientras se arrastra')
def _():
    tmp_base()
    g.guardar_orden(g.clave_orden('admin', g.socket.gethostname()), ['Caja', 'Ventas'])
    app = FakeApp(NOMBRES)
    g.instalar(app)
    movs = getattr(app.notebook, 'inserts', 0)
    correr_vigilancia(app, vueltas=5)
    assert getattr(app.notebook, 'inserts', 0) == movs and len(app.afters) == 1 and app.afters[0][0] == 700
    app.notebook.agregar('Nueva')
    app._gv51_drag = {'activo': True}
    correr_vigilancia(app, vueltas=1)
    assert app.notebook.nombres()[-1] == 'Nueva' and getattr(app.notebook, 'inserts', 0) == movs   # arrastrando: no toca nada
    app._gv51_drag = None
    correr_vigilancia(app, vueltas=1)


@caso('Restablecer orden original recupera el orden del programa aunque alguna pestaña haya aparecido tarde')
def _():
    tmp_base()
    app = FakeApp(['Listas', 'Clientes', 'Ventas', 'Caja'])
    g.instalar(app)
    app.notebook.agregar('Productos', pos=1)             # el programa la pone segunda
    correr_vigilancia(app)
    default = ['Listas', 'Productos', 'Clientes', 'Ventas', 'Caja']
    assert app.notebook.nombres() == default
    g.mover_pestana(app, app.notebook.tabs()[4], -3)
    g.mover_pestana(app, app.notebook.tabs()[2], -1)
    assert app.notebook.nombres() != default
    assert g.restablecer_orden(app) and app.notebook.nombres() == default
    correr_vigilancia(app)
    assert app.notebook.nombres() == default and g.cargar_orden(g.clave_de_app(app)) == []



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
