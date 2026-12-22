# -*- coding: utf-8 -*-
"""PASO 53 - TIPO DE PRECIO BASE PREFERIDO, UNO POR CADA LISTA DE PRECIOS.

Cuando se elige a mano el "Precio base" de una lista (G5, G3, G1, PRECIO, etc.) esa elección queda guardada como
PREFERENCIA de esa lista, por usuario y por PC (archivo PRECIO_BASE_PREFERIDO.json). Cada vez que las listas se
dibujan o se cambia de lista, y al abrir el programa, se vuelve a aplicar la preferencia de cada lista, siempre que la
lista tenga esa columna. La preferencia solo cambia cuando la persona elige otro tipo de precio (o cambia la moneda de
la lista, que ajusta la columna a propósito) y sigue a la lista si se la renombra.

No modifica los datos de las listas en la base ni el cálculo de precios: solo fija qué columna está seleccionada.
"""
from __future__ import annotations

import json
import os
from typing import Any

from gv_core_config import BASE_DIR

ARCHIVO = 'PRECIO_BASE_PREFERIDO.json'
FILAS_A_REVISAR = 60


# ----------------------------------------------------------------------------
# Almacenamiento (por usuario y PC)
# ----------------------------------------------------------------------------
def id_lista(nombre: Any) -> str:
    return str(nombre or '').strip().casefold()


def _ruta() -> str:
    return os.path.join(BASE_DIR, ARCHIVO)


def _leer(ruta: str | None = None) -> dict:
    try:
        with open(ruta or _ruta(), 'r', encoding='utf-8') as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def cargar_preferencias(clave: str, ruta: str | None = None) -> dict[str, str]:
    prefs = (_leer(ruta).get('preferencias') or {}).get(clave) or {}
    return {str(k): str(v) for k, v in prefs.items() if str(k).strip() and str(v).strip()}


def _escribir(clave: str, prefs: dict[str, str], ruta: str | None = None) -> bool:
    ruta = ruta or _ruta()
    try:
        data = _leer(ruta)
        todas = dict(data.get('preferencias') or {})
        todas[clave] = dict(prefs)
        tmp = ruta + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump({'version': 1, 'preferencias': todas}, fh, ensure_ascii=False, indent=1)
        os.replace(tmp, ruta)
        return True
    except Exception:
        return False


def guardar_preferencia(clave: str, nombre_lista: str, key: str, ruta: str | None = None) -> bool:
    lid, key = id_lista(nombre_lista), str(key or '').strip()
    if not lid or not key:
        return False
    prefs = cargar_preferencias(clave, ruta)
    if prefs.get(lid) == key:
        return True
    prefs[lid] = key
    return _escribir(clave, prefs, ruta)


def mover_preferencia(clave: str, nombre_viejo: str, nombre_nuevo: str, ruta: str | None = None) -> bool:
    """La preferencia acompaña a la lista cuando se la renombra."""
    viejo, nuevo = id_lista(nombre_viejo), id_lista(nombre_nuevo)
    if not viejo or not nuevo or viejo == nuevo:
        return False
    prefs = cargar_preferencias(clave, ruta)
    if viejo not in prefs:
        return False
    prefs[nuevo] = prefs.pop(viejo)
    return _escribir(clave, prefs, ruta)


# ----------------------------------------------------------------------------
# Lógica de aplicación (pura)
# ----------------------------------------------------------------------------
def columnas_disponibles(lst: dict) -> list[str]:
    cols: list[str] = []
    for k in list(lst.get('price_keys') or []):
        ks = str(k or '').strip()
        if ks and ks not in cols:
            cols.append(ks)
    for r in list(lst.get('rows') or [])[:FILAS_A_REVISAR]:
        prices = r.get('prices', {}) if isinstance(r, dict) else {}
        if isinstance(prices, dict):
            for k in prices.keys():
                ks = str(k or '').strip()
                if ks and ks not in cols:
                    cols.append(ks)
    return cols


def columna_real(lst: dict, preferida: str) -> str:
    """La columna de la lista que corresponde a la preferencia (sin distinguir mayúsculas), o ''."""
    pref = str(preferida or '').strip()
    if not pref:
        return ''
    cols = columnas_disponibles(lst)
    if pref in cols:
        return pref
    pl = pref.lower()
    for c in cols:
        if c.lower() == pl:
            return c
    return ''


def aplicar_a_listas(listas: list[dict], prefs: dict[str, str]) -> int:
    """Fija ``selected_key`` en memoria según las preferencias. Devuelve cuántas listas cambió.
    No guarda nada: es sólo para que la lista muestre (y use) el tipo de precio elegido."""
    cambios = 0
    for lst in list(listas or []):
        if not isinstance(lst, dict):
            continue
        pref = prefs.get(id_lista(lst.get('nombre')))
        if not pref:
            continue
        real = columna_real(lst, pref)
        if real and str(lst.get('selected_key') or '') != real:
            lst['selected_key'] = real
            cambios += 1
    return cambios


# ----------------------------------------------------------------------------
# Enganche con la aplicación
# ----------------------------------------------------------------------------
def _clave(app: Any) -> str:
    try:
        from gv_core_tabs_orden import clave_de_app
        return clave_de_app(app)
    except Exception:
        return 'default'


def aplicar_en_app(app: Any) -> int:
    try:
        if getattr(app, '_gv53_suspendido', False):
            return 0   # durante una acción manual del usuario (elegir precio / cambiar moneda) no se pisa su elección
        prefs = cargar_preferencias(_clave(app))
        if not prefs:
            return 0
        return aplicar_a_listas(getattr(app, 'listas', []) or [], prefs)
    except Exception:
        return 0


def _lista_actual(app: Any) -> dict | None:
    try:
        idx = app._listas_current_index()
        if idx is None or idx < 0:
            return None
        return (getattr(app, 'listas', []) or [])[idx]
    except Exception:
        return None


def recordar_eleccion(app: Any) -> bool:
    """Guarda como preferencia de la lista actual la columna que quedó elegida."""
    lst = _lista_actual(app)
    if not lst:
        return False
    key = str(lst.get('selected_key') or '').strip()
    try:
        elegida = str(app.price_key_var.get() or '').strip()
        if elegida:
            key = elegida
    except Exception:
        pass
    return guardar_preferencia(_clave(app), str(lst.get('nombre', '')), key)


def _envolver_antes(cls: Any, nombre: str) -> None:
    """Aplica las preferencias ANTES de ejecutar el método original (para que lea la columna ya fijada)."""
    original = getattr(cls, nombre, None)
    if not callable(original) or getattr(original, '_gv53', False):
        return

    def nuevo(self: Any, *args: Any, **kwargs: Any) -> Any:
        aplicar_en_app(self)
        return original(self, *args, **kwargs)

    nuevo._gv53 = True  # type: ignore[attr-defined]
    nuevo.__name__ = getattr(original, '__name__', nombre)
    setattr(cls, nombre, nuevo)


def _envolver_despues_guardando(cls: Any, nombre: str) -> None:
    """Ejecuta el método original y, si el usuario cambió la columna, la recuerda como preferencia."""
    original = getattr(cls, nombre, None)
    if not callable(original) or getattr(original, '_gv53', False):
        return

    def nuevo(self: Any, *args: Any, **kwargs: Any) -> Any:
        self._gv53_suspendido = True
        try:
            resultado = original(self, *args, **kwargs)
        finally:
            self._gv53_suspendido = False
        try:
            recordar_eleccion(self)
        except Exception:
            pass
        return resultado

    nuevo._gv53 = True  # type: ignore[attr-defined]
    nuevo.__name__ = getattr(original, '__name__', nombre)
    setattr(cls, nombre, nuevo)


def _envolver_renombrar(cls: Any) -> None:
    original = getattr(cls, '_listas_renombrar', None)
    if not callable(original) or getattr(original, '_gv53', False):
        return

    def nuevo(self: Any, *args: Any, **kwargs: Any) -> Any:
        lst = _lista_actual(self)
        viejo = str((lst or {}).get('nombre', ''))
        resultado = original(self, *args, **kwargs)
        try:
            idx = self._listas_current_index()
            nuevo_nombre = str((getattr(self, 'listas', []) or [])[idx].get('nombre', '')) if idx is not None else ''
            if viejo and nuevo_nombre and id_lista(viejo) != id_lista(nuevo_nombre):
                mover_preferencia(_clave(self), viejo, nuevo_nombre)
        except Exception:
            pass
        return resultado

    nuevo._gv53 = True  # type: ignore[attr-defined]
    cls._listas_renombrar = nuevo


def bind_listas_precio_pref_methods(cls: Any) -> None:
    """Conecta el PASO 53 a GestorApp (se llama al final del programa principal)."""
    _envolver_antes(cls, '_render_listas_tabs')
    _envolver_antes(cls, '_listas_on_change_tab')
    _envolver_despues_guardando(cls, '_listas_set_price_key')     # elección manual en "Precio base"
    _envolver_despues_guardando(cls, '_listas_set_moneda')        # el cambio de moneda ajusta la columna a propósito
    _envolver_renombrar(cls)
