# -*- coding: utf-8 -*-
"""PASO 51 - PESTAÑAS REORDENABLES CON EL MOUSE + ATAJOS DE TECLADO.

* Arrastrar una pestaña con el botón izquierdo para cambiarle el lugar.
* El orden se guarda por usuario y por PC (ORDEN_PESTANIAS.json) y se recupera al abrir el programa.
* Clic derecho sobre una pestaña: mover a izquierda/derecha y "Restablecer orden original".
* Ctrl+Tab / Ctrl+Re Pág: pestaña siguiente. Ctrl+Shift+Tab / Ctrl+Av Pág: pestaña anterior.
  (Alt+Tab no se puede usar: es el cambio de programas de Windows y ninguna aplicación puede capturarlo.)

No modifica las pestañas ni su contenido: solo su posición en el Notebook. Las pestañas siguen
identificándose por su nombre, igual que antes, así que el resto del programa no se entera del cambio de orden.
"""
from __future__ import annotations

import json
import os
import socket
from typing import Any, Callable

from gv_core_config import BASE_DIR

ARCHIVO_ORDEN = 'ORDEN_PESTANIAS.json'
UMBRAL_ARRASTRE_PX = 15     # movimiento mínimo para que sea un arrastre y no un clic con la mano algo movida
BANDA_VERTICAL_PX = 40      # tolerancia vertical para seguir "dentro" de la barra de pestañas


# ----------------------------------------------------------------------------
# Lógica pura (sin interfaz): se prueba sin ventanas
# ----------------------------------------------------------------------------
def calcular_orden_deseado(actual: list[str], guardado: list[str]) -> list[str]:
    """Orden final: primero las pestañas guardadas que siguen existiendo (en el orden guardado),
    después las que no estaban guardadas (pestañas nuevas) en su orden actual."""
    restantes = list(actual)
    resultado: list[str] = []
    for nombre in guardado or []:
        if nombre in restantes:
            resultado.append(nombre)
            restantes.remove(nombre)
    return resultado + restantes


def fusionar_orden(actual: list[str], previo: list[str]) -> list[str]:
    """Orden a guardar: el actual, conservando la posición relativa de las pestañas que todavía no existen
    (por ejemplo porque el programa las crea unos segundos después de abrirse). Cada pestaña faltante se
    coloca justo después de la pestaña que la precedía en el orden guardado antes."""
    resultado = list(actual)
    previo = list(previo or [])
    for i, nombre in enumerate(previo):
        if nombre in resultado:
            continue
        pos = 0
        for j in range(i - 1, -1, -1):
            if previo[j] in resultado:
                pos = resultado.index(previo[j]) + 1
                break
        resultado.insert(pos, nombre)
    return resultado


def siguiente_indice(actual: int, total: int, delta: int, habilitadas: list[bool] | None = None) -> int:
    """Índice de la pestaña siguiente (delta=+1) o anterior (delta=-1), con vuelta al otro extremo,
    salteando las pestañas ocultas o deshabilitadas. Devuelve ``actual`` si no hay otra."""
    if total <= 0:
        return actual
    hab = habilitadas if habilitadas is not None else [True] * total
    idx = actual
    for _ in range(total):
        idx = (idx + delta) % total
        if idx == actual:
            break
        if hab[idx]:
            return idx
    return actual


def clave_orden(usuario: str = '', equipo: str = '') -> str:
    usuario = (usuario or 'default').strip().lower() or 'default'
    equipo = (equipo or '').strip().lower()
    return f'{usuario}@{equipo}' if equipo else usuario


def _ruta_archivo() -> str:
    return os.path.join(BASE_DIR, ARCHIVO_ORDEN)


def cargar_orden(clave: str, ruta: str | None = None) -> list[str]:
    try:
        with open(ruta or _ruta_archivo(), 'r', encoding='utf-8') as fh:
            data = json.load(fh)
        lista = (data.get('ordenes') or {}).get(clave) or []
        return [str(x) for x in lista if str(x).strip()]
    except Exception:
        return []


def guardar_orden(clave: str, orden: list[str] | None, ruta: str | None = None) -> bool:
    """Guarda (o borra, si ``orden`` es None) el orden de una clave. Escritura atómica."""
    ruta = ruta or _ruta_archivo()
    try:
        data: dict[str, Any] = {}
        if os.path.exists(ruta):
            try:
                with open(ruta, 'r', encoding='utf-8') as fh:
                    data = json.load(fh) or {}
            except Exception:
                data = {}
        ordenes = dict(data.get('ordenes') or {})
        if orden is None:
            ordenes.pop(clave, None)
        else:
            ordenes[clave] = [str(x) for x in orden]
        data = {'version': 1, 'ordenes': ordenes}
        tmp = ruta + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
        os.replace(tmp, ruta)
        return True
    except Exception:
        return False


# ----------------------------------------------------------------------------
# Acceso al Notebook (tolerante a errores: nunca debe romper el programa)
# ----------------------------------------------------------------------------
def _tabs(nb: Any) -> list[tuple[str, str, str]]:
    """[(id, texto, estado)] en el orden actual."""
    out = []
    for tid in list(nb.tabs()):
        try:
            texto = str(nb.tab(tid, 'text') or '').strip()
            estado = str(nb.tab(tid, 'state') or 'normal')
        except Exception:
            texto, estado = '', 'normal'
        out.append((tid, texto, estado))
    return out


def _nombres(nb: Any) -> list[str]:
    return [t for _id, t, _e in _tabs(nb)]


def _indice_bajo_mouse(nb: Any, x: int, y: int) -> int | None:
    try:
        return int(nb.index(f'@{x},{y}'))
    except Exception:
        return None


def clave_de_app(app: Any) -> str:
    usuario = ''
    try:
        u = getattr(app, 'usuario_actual', None) or {}
        usuario = str(u.get('usuario') or u.get('nombre') or '')
    except Exception:
        pass
    try:
        equipo = socket.gethostname()
    except Exception:
        equipo = ''
    return clave_orden(usuario, equipo)


def guardar_orden_actual(app: Any) -> bool:
    """Guarda el orden actual SIN perder las posiciones de pestañas que aún no se crearon."""
    clave = clave_de_app(app)
    return guardar_orden(clave, fusionar_orden(_nombres(app.notebook), cargar_orden(clave)))


def registrar_default(app: Any, nombres: list[str]) -> None:
    """Va armando el orden ORIGINAL (el que fija el programa) aunque las pestañas aparezcan de a una:
    cada pestaña nueva se anota después de la que tiene antes en ese momento."""
    base = getattr(app, '_gv51_orden_original', None)
    if base is None:
        base = []
        app._gv51_orden_original = base
    for i, nombre in enumerate(nombres):
        if nombre in base:
            continue
        pos = 0
        for j in range(i - 1, -1, -1):
            if nombres[j] in base:
                pos = base.index(nombres[j]) + 1
                break
        base.insert(pos, nombre)


def aplicar_orden(app: Any, nombres_deseados: list[str]) -> bool:
    """Reordena el Notebook según ``nombres_deseados``. True si cambió algo."""
    nb = app.notebook
    tabs = _tabs(nb)
    ids = {texto: tid for tid, texto, _e in tabs}
    actual = [t for _i, t, _e in tabs]
    final = calcular_orden_deseado(actual, nombres_deseados)
    if final == actual:
        return False
    try:
        seleccionada = nb.select()
    except Exception:
        seleccionada = None
    for pos, nombre in enumerate(final):
        tid = ids.get(nombre)
        if tid is not None:
            nb.insert(pos, tid)
    try:
        if seleccionada:
            nb.select(seleccionada)
    except Exception:
        pass
    return True


# ----------------------------------------------------------------------------
# Arrastre con el mouse
# ----------------------------------------------------------------------------
def _press(app: Any, event: Any) -> None:
    nb = app.notebook
    idx = _indice_bajo_mouse(nb, event.x, event.y)
    if idx is None:
        app._gv51_drag = None
        return
    tabs = _tabs(nb)
    if idx >= len(tabs):
        app._gv51_drag = None
        return
    app._gv51_drag = {'tid': tabs[idx][0], 'x0': event.x, 'y0': event.y, 'last_x': event.x, 'activo': False}


def _motion(app: Any, event: Any) -> None:
    d = getattr(app, '_gv51_drag', None)
    if not d:
        return
    nb = app.notebook
    if not d['activo']:
        if abs(event.x - d['x0']) < UMBRAL_ARRASTRE_PX:
            return
        d['activo'] = True
        try:
            nb.configure(cursor='fleur')
        except Exception:
            pass
    dx = event.x - d['last_x']
    d['last_x'] = event.x
    if dx == 0 or abs(event.y - d['y0']) > BANDA_VERTICAL_PX:
        return
    tabs = _tabs(nb)
    ids = [t[0] for t in tabs]
    if d['tid'] not in ids:
        return
    actual = ids.index(d['tid'])
    destino = _indice_bajo_mouse(nb, event.x, event.y)
    if destino is None:
        # Más allá del último (o antes del primero) según el sentido del movimiento.
        destino = len(ids) - 1 if dx > 0 else 0
    # Histéresis: sólo se mueve en el sentido en que se está arrastrando (evita el "rebote").
    if destino == actual or (destino > actual and dx < 0) or (destino < actual and dx > 0):
        return
    try:
        nb.insert(destino, d['tid'])
        d['moved'] = True
    except Exception:
        pass


def _release(app: Any, event: Any) -> None:
    d = getattr(app, '_gv51_drag', None)
    app._gv51_drag = None
    if not d:
        return
    try:
        app.notebook.configure(cursor='')
    except Exception:
        pass
    if d.get('activo') and d.get('moved'):
        app._gv51_usuario_movio = True
        try:
            app.notebook.select(d['tid'])
        except Exception:
            pass
        guardar_orden_actual(app)


# ----------------------------------------------------------------------------
# Menú contextual (clic derecho)
# ----------------------------------------------------------------------------
def mover_pestana(app: Any, tid: str, delta: int) -> bool:
    nb = app.notebook
    ids = [t[0] for t in _tabs(nb)]
    if tid not in ids:
        return False
    nuevo = ids.index(tid) + delta
    if nuevo < 0 or nuevo >= len(ids):
        return False
    nb.insert(nuevo, tid)
    app._gv51_usuario_movio = True
    guardar_orden_actual(app)
    return True


def restablecer_orden(app: Any) -> bool:
    original = list(getattr(app, '_gv51_orden_original', []) or [])
    guardar_orden(clave_de_app(app), None)
    if not original:
        return False
    app._gv51_usuario_movio = True
    return aplicar_orden(app, original)


def _menu_contextual(app: Any, event: Any) -> None:
    import tkinter as tk
    nb = app.notebook
    idx = _indice_bajo_mouse(nb, event.x, event.y)
    menu = tk.Menu(app, tearoff=0)
    if idx is not None:
        tid = _tabs(nb)[idx][0]
        menu.add_command(label='◀ Mover a la izquierda', command=lambda: mover_pestana(app, tid, -1))
        menu.add_command(label='▶ Mover a la derecha', command=lambda: mover_pestana(app, tid, +1))
        menu.add_separator()
    menu.add_command(label='Restablecer orden original de las pestañas', command=lambda: restablecer_orden(app))
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()
        except Exception:
            pass


# ----------------------------------------------------------------------------
# Atajos de teclado
# ----------------------------------------------------------------------------
def cambiar_pestana(app: Any, delta: int, event: Any = None) -> str | None:
    """Pasa a la pestaña siguiente/anterior. Devuelve 'break' si el atajo se atendió."""
    try:
        # No actuar si hay un diálogo modal abierto o el evento viene de otra ventana.
        if app.grab_current() is not None:
            return None
        if event is not None:
            w = getattr(event, 'widget', None)
            if w is not None and hasattr(w, 'winfo_toplevel') and w.winfo_toplevel() is not app:
                return None
        nb = app.notebook
        tabs = _tabs(nb)
        if len(tabs) < 2:
            return 'break'
        ids = [t[0] for t in tabs]
        try:
            actual = ids.index(nb.select())
        except Exception:
            actual = 0
        hab = [t[2] == 'normal' for t in tabs]
        nuevo = siguiente_indice(actual, len(ids), delta, hab)
        if nuevo != actual:
            nb.select(ids[nuevo])
        return 'break'
    except Exception:
        return None


def _bind_teclas(app: Any) -> None:
    pares = [
        ('<Control-Tab>', +1), ('<Control-Shift-Tab>', -1), ('<Control-ISO_Left_Tab>', -1),
        ('<Control-Next>', +1), ('<Control-Prior>', -1),
    ]
    for secuencia, delta in pares:
        try:
            app.bind_all(secuencia, lambda e, d=delta: cambiar_pestana(app, d, e))
        except Exception:
            pass   # ISO_Left_Tab no existe en Windows: se ignora


# ----------------------------------------------------------------------------
# Instalación
# ----------------------------------------------------------------------------
def instalar(app: Any) -> None:
    """Activa todo sobre la ventana principal ya construida (idempotente)."""
    if getattr(app, '_gv51_instalado', False):
        return
    nb = getattr(app, 'notebook', None)
    if nb is None:
        return
    app._gv51_instalado = True
    app._gv51_drag = None
    app._gv51_usuario_movio = False
    app._gv51_firma = None
    app._gv51_orden_original = []
    registrar_default(app, _nombres(nb))
    nb.bind('<ButtonPress-1>', lambda e: _press(app, e), add='+')
    nb.bind('<B1-Motion>', lambda e: _motion(app, e), add='+')
    nb.bind('<ButtonRelease-1>', lambda e: _release(app, e), add='+')
    nb.bind('<Button-3>', lambda e: _menu_contextual(app, e), add='+')
    _bind_teclas(app)
    _vigilar(app)


def reconciliar(app: Any) -> bool:
    """Si cambió el conjunto de pestañas (aparecieron nuevas) o el usuario, vuelve a aplicar el orden guardado.
    Es idempotente: si nada cambió no hace nada."""
    nb = app.notebook
    nombres = _nombres(nb)
    registrar_default(app, nombres)
    clave = clave_de_app(app)
    firma = (clave, tuple(nombres))
    if firma == getattr(app, '_gv51_firma', None):
        return False
    cambio = False
    guardado = cargar_orden(clave)
    if guardado:
        cambio = aplicar_orden(app, guardado)
    app._gv51_firma = (clave, tuple(_nombres(nb)))
    return cambio


def _vigilar(app: Any, vuelta: int = 0) -> None:
    """Revisa seguido durante los primeros minutos (las pestañas se crean de a poco al abrir el programa) y
    después cada tanto (por ejemplo si se identifica otro usuario)."""
    try:
        d = getattr(app, '_gv51_drag', None)
        if not (d and d.get('activo')):          # nunca mover pestañas mientras se está arrastrando una
            reconciliar(app)
    except Exception:
        pass
    try:
        app.after(700 if vuelta < 260 else 5000, lambda: _vigilar(app, vuelta + 1))
    except Exception:
        pass


def bind_tabs_orden_methods(cls: Any) -> None:
    """Conecta el PASO 51 a GestorApp: se activa solo cuando la ventana termina de construirse."""
    original = cls.__init__
    if getattr(original, '_gv51_wrapped', False):
        return

    def __init__(self: Any, *args: Any, **kwargs: Any) -> None:
        original(self, *args, **kwargs)
        try:
            self.after(400, lambda: instalar(self))
        except Exception:
            pass

    __init__._gv51_wrapped = True  # type: ignore[attr-defined]
    cls.__init__ = __init__
