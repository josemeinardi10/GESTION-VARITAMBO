# -*- coding: utf-8 -*-
"""PASO 52 - ENVÍO POR WHATSAPP: mensaje según el documento + archivo listo para adjuntar.

* Mensaje: "Hola! Te envío la factura. Saludos!" (o "... pendiente. Saludos!" si el documento tiene saldo por cobrar).
* El PDF se copia al portapapeles como ARCHIVO (en el chat de WhatsApp: Ctrl+V y Enter) y además se abre el
  Explorador de Windows con el PDF seleccionado (para arrastrarlo al chat si el Ctrl+V no alcanza).
* WhatsApp solo admite precargar el texto en el enlace del chat; el adjunto no se puede pasar por ahí.
  El mensaje nunca se envía solo: siempre queda para que se revise y se apriete Enter.
"""
from __future__ import annotations

import os
import subprocess
import sys
from typing import Any, Callable

TOLERANCIA = 0.01

# categoría -> (artículo, nombre)
CATEGORIAS: dict[str, tuple[str, str]] = {
    'factura': ('la', 'factura'),
    'recibo': ('el', 'recibo'),
    'resumen de cuenta': ('el', 'resumen de cuenta'),
    'remito': ('el', 'remito'),
    'orden de servicio': ('la', 'orden de servicio'),
}


def texto_whatsapp(categoria: str = '', pendiente: bool | None = False) -> str:
    """Texto del mensaje. Categoría desconocida -> texto genérico (nunca falla)."""
    cat = str(categoria or '').strip().lower()
    if cat not in CATEGORIAS:
        return 'Hola! Te envío el comprobante. Saludos!'
    articulo, nombre = CATEGORIAS[cat]
    extra = ' pendiente' if pendiente else ''
    return f'Hola! Te envío {articulo} {nombre}{extra}. Saludos!'


# ----------------------------------------------------------------------------
# ¿Está pendiente? True = tiene saldo por cobrar, False = no, None = no se puede saber (mensaje neutro)
# ----------------------------------------------------------------------------
def _clientes_resumen(app: Any) -> dict[str, dict]:
    try:
        return dict((getattr(app, 'resumenes', {}) or {}).get('clientes', {}) or {})
    except Exception:
        return {}


def _pendiente_item(app: Any, obj: dict, item: dict) -> float:
    from gv_core_ctacte import _res_item_pendiente_monto
    return float(_res_item_pendiente_monto(obj, item) or 0.0)


def _estado_items(app: Any, items_por_obj: list[tuple[dict, dict]]) -> bool | None:
    if not items_por_obj:
        return None
    for obj, it in items_por_obj:
        if not it.get('paid', False) and _pendiente_item(app, obj, it) > TOLERANCIA:
            return True
    return False


def pendiente_factura(app: Any, rec: dict | None) -> bool | None:
    """Factura con ítem en Resúmenes de Cuenta: pendiente si el ítem todavía debe plata.
    Sin ítem (por ejemplo una factura de contado) no hay deuda registrada: se informa None."""
    try:
        rid = int((rec or {}).get('id', 0) or 0)
        if rid <= 0:
            return None
        cae = str((rec or {}).get('cae', '') or '').strip()
        hallados = []
        for obj in _clientes_resumen(app).values():
            for it in list((obj or {}).get('items', []) or []):
                try:
                    if int(it.get('origen_factura_id', 0) or 0) != rid:
                        continue
                except Exception:
                    continue
                cae_it = str(it.get('cae', '') or '').strip()
                if cae and cae_it and cae != cae_it:
                    continue
                hallados.append((obj, it))
        return _estado_items(app, hallados)
    except Exception:
        return None


def pendiente_remito(app: Any, row: dict | None) -> bool | None:
    """Remito a cuenta corriente: pendiente si alguno de sus ítems debe plata. 'Solo entrega' -> None."""
    try:
        ids = {int(x) for x in list((row or {}).get('ctacte_item_ids') or []) if int(x or 0) > 0}
        if not ids:
            return None
        key = str((row or {}).get('cliente_key', '') or '')
        objs = _clientes_resumen(app)
        obj = objs.get(key)
        if obj is None:
            return None
        hallados = [(obj, it) for it in list(obj.get('items', []) or []) if int(it.get('id', 0) or 0) in ids]
        return _estado_items(app, hallados)
    except Exception:
        return None


def pendiente_orden_servicio(app: Any, rec: dict | None) -> bool | None:
    """Orden de servicio vinculada a un ítem de cuenta corriente por su uid."""
    try:
        uid = str((rec or {}).get('uid', '') or (rec or {}).get('id', '') or '').strip()
        if not uid:
            return None
        hallados = []
        for obj in _clientes_resumen(app).values():
            for it in list((obj or {}).get('items', []) or []):
                if str(it.get('origen_orden_uid', '') or '').strip() == uid:
                    hallados.append((obj, it))
        return _estado_items(app, hallados)
    except Exception:
        return None


def pendiente_resumen(app: Any, key: str) -> bool | None:
    """Resumen de cuenta: pendiente si el cliente tiene saldo por cobrar."""
    try:
        if not key:
            return None
        calc = app._calc_resumen(key)
        return float(calc.get('saldo_pend', 0.0) or 0.0) > TOLERANCIA
    except Exception:
        return None


def categoria_remito(row: dict | None) -> str:
    """'orden de servicio' si el registro viene de una orden de servicio; si no, 'remito'."""
    r = row or {}
    for k in ('origen_orden_servicio_uid', 'origen_orden_uid', 'orden_servicio_uid', 'os_uid'):
        if str(r.get(k, '') or '').strip():
            return 'orden de servicio'
    if 'ORDEN' in str(r.get('origen', '') or r.get('tipo_documento', '') or '').upper():
        return 'orden de servicio'
    return 'remito'


# ----------------------------------------------------------------------------
# Archivo al portapapeles (Windows) + Explorador + chat
# ----------------------------------------------------------------------------
def copiar_archivo_portapapeles(path: str, timeout: float = 12.0) -> bool:
    """Copia el ARCHIVO al portapapeles de Windows (como al hacer Ctrl+C sobre él en el Explorador).

    Usa PowerShell (Set-Clipboard -LiteralPath), que viene con Windows. Devuelve False si no se pudo.
    """
    try:
        if not path or not os.path.exists(path) or not sys.platform.startswith('win'):
            return False
        ruta = os.path.abspath(path).replace("'", "''")
        cmd = ['powershell', '-NoProfile', '-NonInteractive', '-Command', f"Set-Clipboard -LiteralPath '{ruta}'"]
        flags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
        res = subprocess.run(cmd, capture_output=True, timeout=timeout, creationflags=flags)
        return res.returncode == 0
    except Exception:
        return False


def mostrar_aviso(app: Any, texto: str, ms: int = 8000) -> None:
    """Cartelito flotante (no bloquea, se cierra solo) arriba de WhatsApp."""
    try:
        import tkinter as tk
        w = tk.Toplevel(app)
        w.overrideredirect(True)
        w.attributes('-topmost', True)
        w.configure(bg='#111827')
        tk.Label(w, text=texto, bg='#111827', fg='white', font=('Segoe UI', 11, 'bold'),
                 justify='left', padx=16, pady=12, wraplength=420).pack()
        w.update_idletasks()
        sw, sh = w.winfo_screenwidth(), w.winfo_screenheight()
        w.geometry(f'+{max(0, sw - w.winfo_reqwidth() - 30)}+{max(0, sh - w.winfo_reqheight() - 90)}')
        w.after(ms, w.destroy)
        w.bind('<Button-1>', lambda e: w.destroy())
    except Exception:
        pass


def enviar_whatsapp(app: Any, *, telefono: str, pdf_path: str, categoria: str, pendiente: bool | None,
                    abrir_chat: Callable[[str, str], None] | None = None,
                    abrir_explorador: Callable[[str], None] | None = None,
                    copiar: Callable[[str], bool] | None = None,
                    aviso: Callable[[str], None] | None = None,
                    programar: Callable[[int, Callable[[], None]], Any] | None = None) -> dict:
    """Orquesta el envío. Todo es inyectable para poder probarlo sin ventanas ni Windows."""
    abrir_chat = abrir_chat or app._abrir_whatsapp_desktop_chat
    abrir_explorador = abrir_explorador or app._open_explorer_select
    copiar = copiar or copiar_archivo_portapapeles
    aviso = aviso or (lambda t: mostrar_aviso(app, t))
    programar = programar or (lambda ms, fn: app.after(ms, fn))

    texto = texto_whatsapp(categoria, pendiente)
    copiado = False
    explorador = False
    if pdf_path and os.path.exists(pdf_path):
        copiado = bool(copiar(pdf_path))
        try:
            abrir_explorador(pdf_path)
            explorador = True
        except Exception:
            explorador = False

    def abrir() -> None:
        try:
            abrir_chat(telefono, texto)
        finally:
            if copiado:
                aviso('📎 El PDF ya está copiado.\nEn el chat de WhatsApp apretá  Ctrl+V  y luego Enter para enviarlo.\n'
                      '(También lo tenés seleccionado en el Explorador para arrastrarlo.)')
            elif explorador:
                aviso('📎 El PDF quedó seleccionado en el Explorador.\nArrastralo al chat de WhatsApp para enviarlo.')

    # El chat se abre al final (con un respiro) para que WhatsApp quede por delante del Explorador.
    programar(900 if explorador else 0, abrir)
    return {'texto': texto, 'copiado': copiado, 'explorador': explorador}
