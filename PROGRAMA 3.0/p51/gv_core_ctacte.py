# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import os
import threading
import time
import traceback
from datetime import datetime
import tkinter as tk
from tkinter import messagebox
from tkinter import ttk

from gv_core_logs import log_event

from gv_core_utils import (
    abrir_pdf,
    askstring_modal,
    es_forma_cheque,
    fmt_money_es,
    hoy_str,
    parse_fecha_ddmmyyyy,
    safe_float,
    solo_digitos,
    imprimir_pdf,
    resolver_ruta_archivo_generado,
)


def _rec_trace(self, etapa: str, detalle: str = ''):
    try:
        log_event('RECIBOS_TRACE', f'ui_guardar::{etapa}', detalle=detalle)
    except Exception:
        pass
    try:
        self.update_idletasks()
    except Exception:
        pass

from gv_core_services import (
    svc_recibo_editar,
    svc_recibo_eliminar,
    svc_recibo_guardar,
    svc_resumen_delete_preview,
    svc_resumen_eliminar,
    svc_resumen_generar,
    svc_resumen_guardar_saldo_pendiente,
)


def _ctacte_key(value) -> str:
    return str(value or '').strip()




def _res_item_oculto_por_reemplazo(item: dict | None) -> bool:
    item = item if isinstance(item, dict) else {}
    return bool(
        item.get('ctacte_reemplazado_por_factura')
        or item.get('reemplazado_ctacte')
        or item.get('reemplazado_por_factura_id')
    )

def _ctacte_cliente_find(self, key: str):
    key_txt = _ctacte_key(key)
    if not key_txt:
        return None
    try:
        finder = getattr(self, '_cli_find_by_key', None)
        if callable(finder):
            row = finder(key_txt)
            if row is not None:
                return row
    except Exception:
        pass
    for row in list(getattr(self, 'clientes', []) or []):
        try:
            row_key = self._cli_key_for_record(row, ensure=False)
        except Exception:
            row_key = solo_digitos(row.get('cuit', '')) or str(row.get('_uid', '') or '').strip()
        if str(row_key or '').strip() == key_txt:
            return row
    return None

def _res_get_obj(self, cuit_norm: str) -> dict:
    self.resumenes.setdefault("_meta", {}).setdefault("next_stmt_num", 1)
    self.resumenes.setdefault("_meta", {}).setdefault("next_item_id", 1)
    self.resumenes.setdefault("clientes", {})
    cdict = self.resumenes["clientes"]
    if cuit_norm not in cdict:
        cdict[cuit_norm] = {"saldo_base": 0.0, "iva_pct": 0.0, "items": [], "stmts": []}
    obj = cdict[cuit_norm]
    old_key = "saldo_" + "anterior"
    if old_key in obj and "saldo_base" not in obj:
        obj["saldo_base"] = obj.get(old_key, 0.0)
    obj.setdefault("saldo_base", 0.0)
    obj.setdefault("iva_pct", 0.0)
    obj.setdefault("items", [])
    obj.setdefault("stmts", [])
    for it in obj["items"]:
        it.setdefault("paid", False)
    for st in obj["stmts"]:
        st.setdefault("paid", False)
        st.setdefault("paid_fecha", None)
        st.setdefault("item_ids", [])
        st.setdefault("recibo_nums", [])
    return obj

def _rec_list(self, cuit_norm: str) -> list:
    self.recibos.setdefault("_meta", {}).setdefault("next_num", 1)
    self.recibos.setdefault("clientes", {})
    self.recibos["clientes"].setdefault(cuit_norm, [])
    for r in self.recibos["clientes"][cuit_norm]:
        r.setdefault("applied_stmt", None)  # statement where it was applied (None = new)
        r.setdefault("items", [])
        r.setdefault("monto_total", 0.0)
        r.setdefault("pdf_path", "")
        r.setdefault("observaciones", "")
    return self.recibos["clientes"][cuit_norm]



def _res_item_total_bruto(obj: dict | None, item: dict | None) -> float:
    """Total bruto del ítem de resumen (monto + IVA), redondeado a 2 decimales."""
    obj = obj if isinstance(obj, dict) else {}
    item = item if isinstance(item, dict) else {}
    try:
        base = float(item.get("monto", 0.0) or 0.0)
    except Exception:
        base = 0.0
    try:
        iva_pct = item.get("iva_pct", obj.get("iva_pct", 0.0))
        iva_pct = float(obj.get("iva_pct", 0.0) if iva_pct in (None, "") else iva_pct)
    except Exception:
        iva_pct = 0.0
    return round(float(base) * (1.0 + float(iva_pct) / 100.0), 2)


def _res_item_pagado_monto(item: dict | None) -> float:
    """Suma pagos parciales/recibos aplicados al ítem sin depender del flag paid."""
    item = item if isinstance(item, dict) else {}
    pagos_raw = item.get("pagos_recibos", None)
    if pagos_raw is None:
        pagos_raw = item.get("pagos_parciales", None)
    if isinstance(pagos_raw, list):
        total = 0.0
        try:
            for p in pagos_raw:
                if not isinstance(p, dict):
                    continue
                total += float(p.get("monto", 0.0) or 0.0)
        except Exception:
            pass
        return round(max(0.0, float(total or 0.0)), 2)
    total = 0.0
    for k in ("monto_pagado", "pagado_monto", "importe_pagado"):
        try:
            v = item.get(k, None)
            if v not in (None, ""):
                total = max(float(total), float(v or 0.0))
        except Exception:
            pass
    return round(max(0.0, float(total or 0.0)), 2)


def _res_item_pendiente_monto(obj: dict | None, item: dict | None) -> float:
    item = item if isinstance(item, dict) else {}
    total = _res_item_total_bruto(obj, item)
    if bool(item.get("paid", False)):
        return 0.0
    return round(max(0.0, float(total) - _res_item_pagado_monto(item)), 2)


def _res_item_estado_pago(obj: dict | None, item: dict | None) -> str:
    item = item if isinstance(item, dict) else {}
    if bool(item.get("paid", False)):
        return "SI"
    pagado = _res_item_pagado_monto(item)
    if pagado > 0.0:
        return f"PARCIAL ({fmt_money_es(pagado)})"
    return "NO"

def _res_item_estado_tag(obj: dict | None, item: dict | None) -> str:
    """V_FIX_COLOR_PAGADOS: tag de color para la fila según el estado de pago.
    'gv_pagado' solo si está saldado del todo (o queda <= 1 centavo de
    diferencia por redondeo). 'gv_parcial' si tiene un pago parcial real, por
    chico que sea el saldo pendiente: nunca se marca como pagado un ítem que
    todavía debe plata, así el saldo pendiente sigue viéndose y sumando."""
    item = item if isinstance(item, dict) else {}
    if bool(item.get("paid", False)):
        return "gv_pagado"
    pendiente = _res_item_pendiente_monto(obj, item)
    if pendiente <= 0.01:
        return "gv_pagado"
    if _res_item_pagado_monto(item) > 0.0:
        return "gv_parcial"
    return ""


def _gv_saldo_favor_disponible(obj: dict | None) -> float:
    """V_FIX_SALDO_A_FAVOR: cuánto saldo a favor (a cuenta) tiene el cliente
    ANTES de contar los ítems pendientes — mismo cálculo que usa el resumen
    de cuenta para 'saldo pendiente anterior', pero acá solo interesa cuando
    da negativo (el cliente tiene plata a favor)."""
    obj = obj if isinstance(obj, dict) else {}
    try:
        saldo_base = float(obj.get('saldo_base', 0.0) or 0.0)
    except Exception:
        saldo_base = 0.0
    last_total = 0.0
    try:
        stmts = [s for s in (obj.get('stmts') or []) if s.get('kind', 'RESUMEN') == 'RESUMEN']
        if stmts:
            last_stmt = max(stmts, key=lambda s: int(s.get('num', 0) or 0))
            last_total = float(last_stmt.get('total', 0.0) or 0.0)
    except Exception:
        last_total = 0.0
    saldo_pend_anterior = last_total + saldo_base
    return max(0.0, -float(saldo_pend_anterior))


def _gv_estado_con_saldo_favor_por_cliente(obj: dict | None) -> dict:
    """V_FIX_SALDO_A_FAVOR: recorre TODOS los ítems pendientes de un cliente
    (del más viejo al más nuevo, por orden de carga) y les va asignando el
    saldo a favor que tenga disponible, como si fuera un pago automático.
    No modifica nada guardado (no toca pagos_recibos ni 'paid') — es un
    cálculo de solo lectura para pintar el color y el texto de estado, así
    que es retroactivo por naturaleza: se recalcula desde cero cada vez,
    sobre TODOS los ítems, no solo los nuevos.
    Devuelve {item_id: (tag, texto_estado)}."""
    obj = obj if isinstance(obj, dict) else {}
    resultado: dict[int, tuple[str, str]] = {}
    credito_disponible = _gv_saldo_favor_disponible(obj)
    items = [it for it in (obj.get('items') or []) if not _res_item_oculto_por_reemplazo(it)]

    def _orden(it):
        try:
            return int(it.get('id', 0) or 0)
        except Exception:
            return 0

    for it in sorted(items, key=_orden):
        try:
            iid = int(it.get('id', 0) or 0)
        except Exception:
            iid = 0
        tag_real = _res_item_estado_tag(obj, it)
        texto_real = _res_item_estado_pago(obj, it)
        if tag_real == "gv_pagado" or credito_disponible <= 0.0:
            resultado[iid] = (tag_real, texto_real)
            continue
        pendiente_real = _res_item_pendiente_monto(obj, it)
        if pendiente_real <= 0.0:
            resultado[iid] = (tag_real, texto_real)
            continue
        cubierto = min(pendiente_real, credito_disponible)
        credito_disponible = round(credito_disponible - cubierto, 2)
        if (pendiente_real - cubierto) <= 0.01:
            resultado[iid] = ("gv_pagado", "SI (saldo a favor)")
        else:
            ya_pagado = _res_item_pagado_monto(it)
            resultado[iid] = (
                "gv_parcial",
                f"PARCIAL ({fmt_money_es(ya_pagado + cubierto)}) c/ saldo a favor",
            )
    return resultado


def _gv_ctacte_item_index(self):
    """V_FIX_COLOR_PAGADOS / V_FIX_SALDO_A_FAVOR: índice de solo lectura de
    TODOS los ítems de cuenta corriente de TODOS los clientes, ya con el
    color/estado final calculado (incluyendo el saldo a favor de cada
    cliente aplicado a sus ítems pendientes), para poder resaltar en verde/
    amarillo las filas de Órdenes de Servicio, Facturas y Remitos sin tener
    que recorrer todo de nuevo por cada fila. Se arma una vez por refresco
    de pantalla (no modifica nada)."""
    idx_by_id: dict[int, dict] = {}
    idx_by_factura: dict[str, list[dict]] = {}
    try:
        clientes = self.resumenes.get('clientes', {}) or {}
    except Exception:
        return idx_by_id, idx_by_factura
    for obj in clientes.values():
        try:
            estados_credito = _gv_estado_con_saldo_favor_por_cliente(obj)
        except Exception:
            estados_credito = {}
        for it in (obj.get('items') or []):
            try:
                iid = int(it.get('id') or 0)
            except Exception:
                iid = 0
            tag, texto = estados_credito.get(iid, (_res_item_estado_tag(obj, it), _res_item_estado_pago(obj, it)))
            entrada = {'obj': obj, 'item': it, 'tag': tag, 'texto': texto}
            if iid > 0:
                idx_by_id[iid] = entrada
            fnum = str(it.get('factura', '') or '').strip()
            if fnum and fnum.upper() != 'REMITO':
                idx_by_factura.setdefault(fnum, []).append(entrada)
    return idx_by_id, idx_by_factura


def _gv_tag_por_id(idx_by_id: dict, item_id) -> str:
    try:
        iid = int(item_id or 0)
    except Exception:
        return ""
    if iid <= 0:
        return ""
    entrada = idx_by_id.get(iid)
    if not entrada:
        return ""
    return str(entrada.get('tag') or "")


def _gv_tag_por_ids(idx_by_id: dict, item_ids) -> str:
    """Para un documento vinculado a VARIOS ítems de cuenta corriente
    (ej. un remito con más de un movimiento): verde solo si todos están
    saldados, amarillo si al menos uno tiene pago parcial o total."""
    tags = []
    for item_id in list(item_ids or []):
        t = _gv_tag_por_id(idx_by_id, item_id)
        if t:
            tags.append(t)
    if not tags:
        return ""
    if all(t == "gv_pagado" for t in tags):
        return "gv_pagado"
    return "gv_parcial"


def _gv_tag_por_factura_numero(idx_by_factura: dict, numero) -> str:
    numero = str(numero or "").strip()
    if not numero:
        return ""
    entradas = idx_by_factura.get(numero)
    if not entradas:
        return ""
    tags = [str(e.get('tag') or "") for e in entradas]
    if tags and all(t == "gv_pagado" for t in tags):
        return "gv_pagado"
    if any(t in ("gv_pagado", "gv_parcial") for t in tags):
        return "gv_parcial"
    return ""

def _calc_resumen(self, cuit_norm: str):
    """Estado de cuenta con saldo pendiente (sin doble conteo):
    - Base = TOTAL del ÚLTIMO resumen (kind='RESUMEN') si existe.
    - Carry = saldo_base (ajustes desde el último resumen; por ejemplo recibos guardados).
    - Saldo pendiente anterior = Base + Carry (se suma UNA sola vez).
    - Periodo nuevo = items sin stmt_num y no pagados (cargos nuevos) - recibos nuevos (applied_stmt None)
      con IVA actual seleccionado.
    """
    obj = self._res_get_obj(cuit_norm)
    iva_pct_actual = float(obj.get("iva_pct", 0.0))
    saldo_base = float(obj.get("saldo_base", 0.0))

    last_total = 0.0
    stmts = [s for s in obj.get("stmts", []) if s.get("kind", "RESUMEN") == "RESUMEN"]
    if stmts:
        try:
            last_stmt = max(stmts, key=lambda s: int(s.get("num", 0)))
        except Exception:
            last_stmt = stmts[-1]
        try:
            last_total = float(last_stmt.get("total", 0.0))
        except Exception:
            last_total = 0.0

    saldo_pend_anterior = float(last_total) + float(saldo_base)

    items = [it for it in list(obj.get("items", []) or []) if not _res_item_oculto_por_reemplazo(it)]
    new_items = [it for it in items if (it.get("stmt_num") is None) and (not it.get("paid", False))]

    # Neto e IVA por ítem. Si un recibo fue aplicado parcialmente a un ítem abierto,
    # solo queda pendiente la parte no cobrada. Se prorratea base/IVA para que el saldo
    # de cuenta corriente no dé por pagado el comprobante completo.
    sum_items_new = 0.0
    sum_iva_items_new = 0.0
    for it in new_items:
        try:
            base = float(it.get("monto", 0.0) or 0.0)
        except Exception:
            base = 0.0
        try:
            pct_it = float(it.get("iva_pct", iva_pct_actual) or iva_pct_actual)
        except Exception:
            pct_it = iva_pct_actual
        iva_val = float(base) * (float(pct_it) / 100.0)
        bruto = round(float(base) + float(iva_val), 2)
        pendiente = _res_item_pendiente_monto(obj, it)
        if bruto > 0.0:
            ratio = max(0.0, min(1.0, float(pendiente) / float(bruto)))
        else:
            ratio = 0.0
        sum_items_new += float(base) * ratio
        sum_iva_items_new += float(iva_val) * ratio

    recs = self._rec_list(cuit_norm)
    new_recs = [r for r in recs if r.get("applied_stmt") is None]
    sum_recs_new = sum(float(r.get("monto_total", 0.0) or 0.0) for r in new_recs)

    # Subtotal (neto) del período nuevo (sin restar pagos). Los pagos se restan al total final.
    subtotal_new = sum_items_new
    iva_new = sum_iva_items_new
    total_new = (sum_items_new + sum_iva_items_new) - sum_recs_new

    saldo_pend = saldo_pend_anterior + total_new

    return {
        "saldo_pend_anterior": float(saldo_pend_anterior),
        "subtotal_new": float(subtotal_new),
        "iva_new": float(iva_new),
        "total_new": float(total_new),
        "saldo_pend": float(saldo_pend),
        "new_items": new_items,
        "new_recs": new_recs,
    }

def _res_refrescar_combo_clientes(self):
    self._refresh_client_combos()

def _res_filtrar_combo_clientes(self):
    t = self.res_cli_buscar_var.get()
    modo = self.res_cli_buscar_por.get()
    clientes = self._ordenar_registros_por_nombre([c for c in self.clientes if self._cliente_match(c, t, modo)])
    vals = [f'{c.get("nombre","")} | CUIT: {c.get("cuit","")}' for c in clientes]
    self.res_combo["values"] = vals

def _res_limpiar_busqueda(self):
    self.res_cli_buscar_var.set("")
    self.res_cli_buscar_por.set("Todos")
    self._res_refrescar_combo_clientes()

def _res_get_selected_key(self) -> str:
    try:
        txt = str(self.res_cliente_var.get() or '').strip()
    except Exception:
        txt = ''

    # Priorizar siempre lo que hoy muestra el combo. Si primero se devuelve
    # res_sel_norm y ese cliente sigue existiendo, al cambiar manualmente de
    # cliente la UI queda pegada al anterior.
    if txt:
        try:
            key = _ctacte_key(self._cuit_from_combo(txt) or '')
        except Exception:
            key = ''
        if not key:
            nombre = txt.split('| CUIT:', 1)[0].strip().lower()
            if nombre:
                candidatos = []
                for row in list(getattr(self, 'clientes', []) or []):
                    try:
                        row_name = str(row.get('nombre', '') or '').strip().lower()
                    except Exception:
                        row_name = ''
                    if row_name == nombre:
                        try:
                            row_key = self._cli_key_for_record(row, ensure=True)
                        except Exception:
                            row_key = solo_digitos(row.get('cuit', '')) or str(row.get('_uid', '') or '').strip()
                        if row_key:
                            candidatos.append(str(row_key).strip())
                if len(candidatos) == 1:
                    key = candidatos[0]
        if key:
            self.res_sel_norm = key
            return key

    key = _ctacte_key(getattr(self, 'res_sel_norm', '') or '')
    if key and _ctacte_cliente_find(self, key):
        return key
    self.res_sel_norm = ''
    return ''

def _res_on_select_cliente(self, _=None):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        return
    obj = self._res_get_obj(self.res_sel_norm)
    self.res_iva_pct_var.set(str(obj.get("iva_pct", 0.0)).rstrip("0").rstrip(".") or "0")
    self._res_refresh_all()

def _res_on_change_iva(self):
    if not self.res_sel_norm:
        return
    obj = self._res_get_obj(self.res_sel_norm)
    try:
        obj["iva_pct"] = float(self.res_iva_pct_var.get() or "0")
    except:
        obj["iva_pct"] = 0.0
    self._save_resumenes()
    self._res_refresh_all()

def _res_toggle_sort_fecha(self):
    self.res_sort_desc = not self.res_sort_desc
    self._res_cargar_items()

def _res_cargar_items(self):
    self.res_tree.delete(*self.res_tree.get_children())
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        return
    obj = self._res_get_obj(self.res_sel_norm)
    items = [it for it in list(obj.get("items", []) or []) if not _res_item_oculto_por_reemplazo(it)]

    def keyf(it):
        d = parse_fecha_ddmmyyyy(it.get("fecha",""))
        return d if d else datetime.min

    items.sort(key=keyf, reverse=self.res_sort_desc)
    for it in items:
        monto_base = float(it.get("monto", 0.0) or 0.0)
        iva_pct = float(it.get("iva_pct", 0.0) or 0.0)
        monto_total = monto_base + (monto_base * iva_pct / 100.0)
        tag = _res_item_estado_tag(obj, it)
        self.res_tree.insert("", "end", values=(
            it.get("orden",""),
            it.get("factura",""),
            it.get("fecha",""),
            fmt_money_es(monto_total),
            (str(it.get("iva_pct","")) if it.get("iva_pct", None) is not None else ""),
            _res_item_estado_pago(obj, it)
        ), tags=((tag,) if tag else ()))

def _res_cargar_pdfs(self):
    self.res_pdfs_tree.delete(*self.res_pdfs_tree.get_children())
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        return
    obj = self._res_get_obj(self.res_sel_norm)
    for st in reversed(obj.get("stmts", [])):
        self.res_pdfs_tree.insert("", "end", values=(
            str(st.get("num","")),
            st.get("fecha",""),
            "SI" if st.get("paid", False) else "NO",
            fmt_money_es(float(st.get('total',0.0))),
            st.get("pdf_path","")
        ))

def _res_guardar_saldo_pendiente(self, do_print: bool = False):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Saldo pendiente", "Seleccioná un cliente.")
        return
    cliente = _ctacte_cliente_find(self, self.res_sel_norm)
    if not cliente:
        messagebox.showwarning("Saldo pendiente", "No se encontró el cliente.")
        return

    calc = self._calc_resumen(self.res_sel_norm)
    saldo = float(calc["saldo_pend"])
    if saldo <= 0:
        messagebox.showinfo("Saldo pendiente", "Este cliente no tiene saldo pendiente.")
        return

    try:
        result = svc_resumen_guardar_saldo_pendiente(
            self,
            sel_norm=self.res_sel_norm,
            cliente=cliente,
            fecha=(self.rec_pago_fecha.get().strip() or hoy_str()),
        )
    except Exception as e:
        messagebox.showerror("Saldo pendiente", f"No se pudo guardar el saldo pendiente:\n{e}")
        return

    self._res_cargar_pdfs()
    warnings = result.get('warnings') or []
    _rec_trace(self, 'despues_warnings', detalle=f'warnings={len(warnings)}')
    ruta_pdf = result.get('ruta_pdf', '')
    if do_print and ruta_pdf:
        self._print_dialog(ruta_pdf)
    else:
        messagebox.showinfo("Saldo pendiente", "PDF guardado.")

def _res_imprimir_seleccionado(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Imprimir", "Seleccioná un cliente.")
        return
    pdf_path = ""
    sel = self.res_pdfs_tree.selection()
    if sel:
        vals = self.res_pdfs_tree.item(sel[0], "values")
        pdf_path = vals[4] if len(vals) >= 5 else ""
    else:
        obj = self._res_get_obj(self.res_sel_norm)
        for st in reversed(obj.get("stmts", [])):
            if st.get("pdf_path"):
                pdf_path = st.get("pdf_path")
                break
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path:
        messagebox.showinfo("Imprimir", "No hay PDF para imprimir.")
        return
    self._print_dialog(pdf_path)

def _res_enviar_pdf(self):
    """Enviar el PDF de resumen de cuenta seleccionado (o el último si no hay selección)."""
    self.res_sel_norm = _res_get_selected_key(self)
    if not getattr(self, "res_sel_norm", None):
        messagebox.showwarning("Enviar", "Seleccioná un cliente.")
        return

    pdf_path = ""
    sel = self.res_pdfs_tree.selection() if hasattr(self, "res_pdfs_tree") else []
    if sel:
        vals = self.res_pdfs_tree.item(sel[0], "values")
        pdf_path = vals[4] if vals and len(vals) >= 5 else ""
    else:
        obj = self._res_get_obj(self.res_sel_norm)
        for st in reversed(obj.get("stmts", [])):
            if st.get("pdf_path"):
                pdf_path = st.get("pdf_path")
                break

    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path or not os.path.exists(pdf_path):
        messagebox.showwarning("Enviar", "No se encontró el PDF del resumen.")
        return

    c = _ctacte_cliente_find(self, self.res_sel_norm)
    default_email = (c or {}).get("email", "")
    default_phone = (c or {}).get("telefono", "")
    try:
        from gv_core_whatsapp_envio import pendiente_resumen
        pend = pendiente_resumen(self, self.res_sel_norm)
    except Exception:
        pend = None
    self._send_dialog_pdf(pdf_path=pdf_path, default_email=default_email, default_phone=default_phone, title="Enviar resumen de cuenta", categoria="resumen de cuenta", pendiente=pend)

def _res_mostrar_pdf_en_carpeta(self):
    """Abre el Explorador de Windows con el PDF del resumen seleccionado ya marcado."""
    sel = self.res_pdfs_tree.selection() if hasattr(self, "res_pdfs_tree") else []
    if not sel:
        messagebox.showinfo("PDF", "Seleccioná un resumen del historial.")
        return
    vals = self.res_pdfs_tree.item(sel[0], "values")
    pdf_path = vals[4] if vals and len(vals) >= 5 else ""
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path or not os.path.exists(pdf_path):
        messagebox.showwarning("PDF", "No se encontró el PDF guardado.")
        return
    self._open_explorer_select(pdf_path)

def _res_pdfs_popup_menu(self, event):
    """Menú contextual (clic derecho) en el historial de PDFs de resúmenes."""
    try:
        iid = self.res_pdfs_tree.identify_row(event.y)
    except Exception:
        iid = ""
    if iid:
        try:
            cur = set(self.res_pdfs_tree.selection())
            if iid not in cur:
                self.res_pdfs_tree.selection_set(iid)
            self.res_pdfs_tree.focus(iid)
        except Exception:
            pass
    else:
        return

    if not hasattr(self, "_res_pdfs_menu") or self._res_pdfs_menu is None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Abrir PDF", command=lambda: self._res_open_pdf_from_history(None))
        m.add_command(label="Imprimir", command=self._res_imprimir_seleccionado)
        m.add_command(label="Enviar...", command=self._res_enviar_pdf)
        m.add_command(label="Mostrar en carpeta", command=self._res_mostrar_pdf_en_carpeta)
        m.add_separator()
        m.add_command(label="Eliminar resumen", command=self._res_eliminar_stmt)
        self._res_pdfs_menu = m

    try:
        self._res_pdfs_menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            self._res_pdfs_menu.grab_release()
        except Exception:
            pass

def _res_open_pdf_from_history(self, _=None):
    sel = self.res_pdfs_tree.selection()
    if not sel:
        return
    pdf_path = self.res_pdfs_tree.item(sel[0], "values")[4]
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if pdf_path and os.path.exists(pdf_path):
        abrir_pdf(pdf_path)
    else:
        messagebox.showwarning("PDF", "No se encontró el PDF guardado.")

def _res_refresh_totals(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        self.res_subtotal_var.set("0,00")
        self.res_iva_monto_var.set("0,00")
        self.res_total_var.set("0,00")
        self.res_saldo_pend_var.set("0,00")
        self.res_rango_var.set("-")
        if hasattr(self, "res_saldo_pend_ant_var"):
            self.res_saldo_pend_ant_var.set("0,00")
        return

    calc = self._calc_resumen(self.res_sel_norm)

    if hasattr(self, "res_saldo_pend_ant_var"):
        self.res_saldo_pend_ant_var.set(fmt_money_es(calc['saldo_pend_anterior']))

    self.res_subtotal_var.set(fmt_money_es(calc['saldo_pend_anterior'] + calc['subtotal_new']))
    self.res_iva_monto_var.set(fmt_money_es(calc['iva_new']))
    self.res_total_var.set(fmt_money_es(calc['saldo_pend']))
    self.res_saldo_pend_var.set(fmt_money_es(calc['saldo_pend']))

    fechas = [parse_fecha_ddmmyyyy(it.get("fecha","")) for it in calc["new_items"]]
    fechas = [d for d in fechas if d]
    self.res_rango_var.set(f"{min(fechas).strftime('%d/%m/%Y')} a {max(fechas).strftime('%d/%m/%Y')}" if fechas else "-")

def _res_refresh_all(self):
    self._res_cargar_items()
    self._res_cargar_pdfs()
    self._res_refresh_totals()
    # also refresh receipts history if same client selected
    if self.rec_sel_norm == self.res_sel_norm:
        self._rec_cargar_historial()

def _res_agregar_item(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Resúmenes", "Seleccioná un cliente.")
        return
    orden = self.res_orden.get().strip()
    factura = self.res_factura.get().strip()
    fecha = self.res_fecha.get().strip()
    monto_txt = self.res_monto.get().strip()
    if not orden and not factura:
        messagebox.showwarning("Resúmenes", "Completá ORDEN/REMITO o FACTURA.")
        return
    if fecha and not parse_fecha_ddmmyyyy(fecha):
        messagebox.showwarning("Resúmenes", "Fecha inválida.")
        return
    try:
        monto = safe_float(monto_txt)
        if monto <= 0:
            messagebox.showwarning("Resúmenes", "El monto debe ser mayor a 0.")
            return
    except:
        messagebox.showwarning("Resúmenes", "Monto inválido.")
        return

    # IVA por ítem (si está vacío usa el IVA general del cliente)
    try:
        iva_txt = (self.res_item_iva_pct_var.get() or "").strip()
        iva_pct_item = safe_float(iva_txt) if iva_txt != "" else safe_float(self.res_iva_pct_var.get() or "0")
    except Exception:
        iva_pct_item = safe_float(self.res_iva_pct_var.get() or "0")

    obj = self._res_get_obj(self.res_sel_norm)
    periodos_cerrados_v119ja = _res_v119ja_periodos_item_y_resumen(self, {}, fecha, obj)
    if periodos_cerrados_v119ja and not _res_v119ja_autorizar_cambio_periodo_cerrado(
        self, periodos_cerrados_v119ja, 'alta de ítem en Resúmenes de cuenta',
        detalle=(orden or factura or fecha), parent=self
    ):
        return
    iid = int(self.resumenes["_meta"]["next_item_id"])
    self.resumenes["_meta"]["next_item_id"] = iid + 1

    obj["items"].append({
        "id": iid,
        "orden": orden,
        "factura": factura,
        "fecha": fecha,
        "monto": float(monto),
        "iva_pct": float(iva_pct_item),
        "paid": False,
        "stmt_num": None,
    })
    try:
        self._save_resumenes()
    finally:
        try:
            setattr(self, '_v119ja_override_periodo_cerrado_once', False)
        except Exception:
            pass
    self.res_orden.set("")
    self.res_factura.set("")
    self.res_fecha.set(hoy_str())
    self.res_monto.set("")
    self.res_item_iva_pct_var.set("")
    self._res_refresh_all()

def _res_eliminar_item(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Resúmenes", "Seleccioná un cliente.")
        return
    sel = self.res_tree.selection()
    if not sel:
        messagebox.showinfo("Resúmenes", "Seleccioná un item.")
        return
    idx_view = self.res_tree.index(sel[0])
    obj = self._res_get_obj(self.res_sel_norm)
    items = list(obj.get("items", []))

    # same sort as view
    def keyf(it):
        d = parse_fecha_ddmmyyyy(it.get("fecha",""))
        return d if d else datetime.min
    items_sorted = sorted(items, key=keyf, reverse=self.res_sort_desc)
    if not (0 <= idx_view < len(items_sorted)):
        return
    target_id = items_sorted[idx_view].get("id")
    target_item = None
    for _it_v119ja in list(obj.get("items", []) or []):
        try:
            if _it_v119ja.get("id") == target_id:
                target_item = _it_v119ja
                break
        except Exception:
            pass
    periodos_cerrados_v119ja = _res_v119ja_periodos_item_y_resumen(self, target_item or {}, '', obj)
    if periodos_cerrados_v119ja and not _res_v119ja_autorizar_cambio_periodo_cerrado(
        self, periodos_cerrados_v119ja, 'eliminación de ítem en Resúmenes de cuenta',
        detalle=str((target_item or {}).get('orden') or (target_item or {}).get('factura') or target_id), parent=self
    ):
        return

    if not messagebox.askyesno("Eliminar", "¿Eliminar este item definitivamente?"):
        return
    obj["items"] = [it for it in obj.get("items", []) if it.get("id") != target_id]
    try:
        self._save_resumenes()
    finally:
        try:
            setattr(self, '_v119ja_override_periodo_cerrado_once', False)
        except Exception:
            pass
    self._res_refresh_all()

def _res_generar_stmt(self, do_print: bool = False):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Resumen", "Seleccioná un cliente.")
        return
    cliente = _ctacte_cliente_find(self, self.res_sel_norm)
    if not cliente:
        messagebox.showwarning("Resumen", "No se encontró el cliente.")
        return

    try:
        iva_pct = float(self.res_iva_pct_var.get() or "0")
    except Exception:
        iva_pct = 0.0

    calc = self._calc_resumen(self.res_sel_norm)
    if not calc['new_items'] and not calc['new_recs'] and calc['saldo_pend_anterior'] <= 0:
        messagebox.showinfo("Resumen", "No hay saldo pendiente ni movimientos nuevos.")
        return

    try:
        result = svc_resumen_generar(
            self,
            sel_norm=self.res_sel_norm,
            cliente=cliente,
            fecha=(self.rec_pago_fecha.get().strip() or hoy_str()),
            iva_pct=iva_pct,
        )
    except Exception as e:
        messagebox.showerror("Resumen", f"No se pudo generar el PDF:\n{e}")
        return

    self._res_refresh_all()
    warnings = result.get('warnings') or []
    _rec_trace(self, 'despues_warnings', detalle=f'warnings={len(warnings)}')
    ruta_pdf = result.get('ruta_pdf', '')
    if do_print and ruta_pdf:
        self._print_dialog(ruta_pdf)

def _res_marcar_stmt_pagado(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Pagado", "Seleccioná un cliente.")
        return
    sel = self.res_pdfs_tree.selection()
    if not sel:
        messagebox.showinfo("Pagado", "Seleccioná un resumen del historial.")
        return
    stmt_num = int(self.res_pdfs_tree.item(sel[0], "values")[0])

    obj = self._res_get_obj(self.res_sel_norm)
    stmt = next((s for s in obj.get("stmts", []) if int(s.get("num", -1)) == stmt_num), None)
    if not stmt:
        messagebox.showwarning("Pagado", "No se encontró el resumen.")
        return
    if stmt.get("paid", False):
        messagebox.showinfo("Pagado", "Ese resumen ya está marcado como pagado.")
        return

    stmt["paid"] = True
    stmt["paid_fecha"] = hoy_str()

    # V119VF1: al marcar un resumen como pagado, también se marcan como pagados
    # los ítems incluidos en ese resumen. Esto permite que facturas, remitos y
    # órdenes vinculadas hereden correctamente el estado de pago en los historiales.
    ids = set()
    for raw_id in list(stmt.get("item_ids", []) or []):
        try:
            ids.add(int(raw_id))
        except Exception:
            continue
    changed_items = 0
    if ids:
        for it in list(obj.get("items", []) or []):
            try:
                iid = int(it.get("id"))
            except Exception:
                continue
            if iid in ids:
                if not bool(it.get("paid", False)):
                    changed_items += 1
                it["paid"] = True
                if not it.get("linked_recibo"):
                    it["paid_by"] = f"RESUMEN:{int(stmt_num)}"

    self._save_resumenes()
    self._res_cargar_pdfs()
    try:
        self._res_cargar_items()
    except Exception:
        pass
    if changed_items:
        messagebox.showinfo("Pagado", f"Resumen marcado como pagado. También se marcaron {changed_items} comprobante(s) incluido(s) como pagados.")
    else:
        messagebox.showinfo("Pagado", "Resumen marcado como pagado.")

def _res_actualizar_stmts_pagados(self, cuit_norm: str, fecha: str | None = None) -> bool:
    """Actualiza automáticamente el estado 'paid' de los Resúmenes.

    Regla:
    - Un Resumen (stmt) queda PAGADO si TODOS los comprobantes (item_ids) incluidos en ese resumen
      están marcados como pagados en obj['items'] (paid=True).
    - Si deja de cumplirse (por ejemplo, se elimina un recibo y se liberan comprobantes), vuelve a NO pagado.

    Devuelve True si hubo cambios.
    """
    cuit_norm = _ctacte_key(cuit_norm)
    if not cuit_norm:
        return False
    try:
        obj = self._res_get_obj(cuit_norm)
    except Exception:
        return False
    if not isinstance(obj, dict):
        return False

    items = obj.get("items", []) or []
    paid_map = {}
    for it in items:
        try:
            iid = int(it.get("id"))
        except Exception:
            continue
        try:
            paid_map[iid] = bool(it.get("paid", False)) or (_res_item_pendiente_monto(obj, it) <= 0.01 and _res_item_pagado_monto(it) > 0.0)
        except Exception:
            paid_map[iid] = bool(it.get("paid", False))

    changed = False
    for stmt in (obj.get("stmts", []) or []):
        try:
            if str(stmt.get("kind", "")).upper() != "RESUMEN":
                continue
            ids = []
            for x in (stmt.get("item_ids", []) or []):
                try:
                    ids.append(int(x))
                except Exception:
                    continue
            if not ids:
                continue

            all_paid = all(paid_map.get(i, False) for i in ids)

            if all_paid and not bool(stmt.get("paid", False)):
                stmt["paid"] = True
                stmt["paid_fecha"] = (fecha or hoy_str())
                changed = True
            elif (not all_paid) and bool(stmt.get("paid", False)):
                stmt["paid"] = False
                stmt["paid_fecha"] = None
                changed = True
        except Exception:
            continue

    return changed

def _rec_refrescar_combo_clientes(self):
    self._refresh_client_combos()


def _rec_get_selected_key(self, txt: str | None = None) -> str:
    try:
        current_txt = str(txt if txt is not None else self.rec_cliente_var.get() or '').strip()
    except Exception:
        current_txt = str(txt or '').strip()

    if current_txt:
        try:
            key = _ctacte_key(self._cuit_from_combo(current_txt) or '')
        except Exception:
            key = ''
        if not key:
            nombre = current_txt.split('| CUIT:', 1)[0].strip().lower()
            if nombre:
                candidatos = []
                for row in list(getattr(self, 'clientes', []) or []):
                    try:
                        row_name = str(row.get('nombre', '') or '').strip().lower()
                    except Exception:
                        row_name = ''
                    if row_name == nombre:
                        try:
                            row_key = self._cli_key_for_record(row, ensure=True)
                        except Exception:
                            row_key = solo_digitos(row.get('cuit', '')) or str(row.get('_uid', '') or '').strip()
                        if row_key:
                            candidatos.append(str(row_key).strip())
                if len(candidatos) == 1:
                    key = candidatos[0]
        if key:
            self.rec_sel_norm = key
            return key

    key = _ctacte_key(getattr(self, 'rec_sel_norm', '') or '')
    if key and _ctacte_cliente_find(self, key):
        return key
    self.rec_sel_norm = ''
    return ''


def _rec_hist_refrescar_lista_clientes(self):
    if not hasattr(self, 'rec_hist_cli_list'):
        return
    try:
        current_norm = _ctacte_key(getattr(self, 'rec_hist_sel_norm', '') or '')
    except Exception:
        current_norm = ''
    try:
        selected = list(getattr(self, 'rec_hist_cli_list').curselection())
        if selected:
            txt = self.rec_hist_cli_list.get(selected[0])
            current_norm = _ctacte_key(self._rec_get_selected_key(txt) or '') or current_norm
    except Exception:
        pass
    try:
        self.rec_hist_cli_list.delete(0, 'end')
    except Exception:
        return
    try:
        t = (self.rec_hist_buscar_var.get() or '').strip()
    except Exception:
        t = ''
    try:
        modo = self.rec_hist_buscar_por.get() or 'Todos'
    except Exception:
        modo = 'Todos'
    try:
        clientes = self._ordenar_registros_por_nombre([c for c in self.clientes if self._cliente_match(c, t, modo)])
    except Exception:
        clientes = list(getattr(self, 'clientes', []) or [])
    selected_idx = None
    for idx, c in enumerate(clientes):
        txt = f'{c.get("nombre","")} | CUIT: {c.get("cuit","")}'
        try:
            self.rec_hist_cli_list.insert('end', txt)
        except Exception:
            continue
        try:
            row_key = self._cli_key_for_record(c, ensure=True)
        except Exception:
            row_key = solo_digitos(c.get('cuit', '')) or str(c.get('_uid', '') or '').strip()
        if current_norm and _ctacte_key(row_key) == current_norm:
            selected_idx = idx
    if selected_idx is not None:
        try:
            self.rec_hist_cli_list.selection_clear(0, 'end')
            self.rec_hist_cli_list.selection_set(selected_idx)
            self.rec_hist_cli_list.activate(selected_idx)
            self.rec_hist_cli_list.see(selected_idx)
        except Exception:
            pass


def _rec_refrescar_visual_multi_pc(self):
    combo_value = ''
    sel_norm = ''
    hist_norm = ''
    docs_selected = set()
    tree_selected_nums = set()

    try:
        combo_value = str(self.rec_cliente_var.get() or '')
    except Exception:
        combo_value = ''
    try:
        sel_norm = _ctacte_key(getattr(self, 'rec_sel_norm', '') or '')
    except Exception:
        sel_norm = ''
    try:
        hist_norm = _ctacte_key(getattr(self, 'rec_hist_sel_norm', '') or '')
    except Exception:
        hist_norm = ''

    try:
        for idx in list(getattr(self, 'rec_docs_list').curselection()):
            row = (getattr(self, 'rec_docs_disponibles', []) or [])[int(idx)]
            docs_selected.add((int(row.get('item_id', 0) or 0), str(row.get('tipo', '') or ''), str(row.get('numero', '') or '')))
    except Exception:
        docs_selected = set()

    try:
        for iid in list(getattr(self, 'rec_tree').selection()):
            vals = self.rec_tree.item(iid, 'values')
            if vals and len(vals) >= 1:
                tree_selected_nums.add(str(vals[0]))
    except Exception:
        tree_selected_nums = set()

    try:
        if str(getattr(self, 'rec_cli_buscar_var').get() or '').strip():
            self._rec_filtrar_combo_clientes()
        else:
            self._rec_refrescar_combo_clientes()
    except Exception:
        try:
            self._rec_refrescar_combo_clientes()
        except Exception:
            pass

    if combo_value and hasattr(self, 'rec_combo'):
        try:
            vals = list(self.rec_combo.cget('values') or [])
        except Exception:
            vals = list(getattr(self.rec_combo, 'values', []) or [])
        if combo_value in vals:
            try:
                self.rec_cliente_var.set(combo_value)
            except Exception:
                pass
        else:
            try:
                combo_norm = _ctacte_key(self._rec_get_selected_key(combo_value) or '')
            except Exception:
                combo_norm = ''
            if combo_norm:
                for row in vals:
                    try:
                        if _ctacte_key(self._rec_get_selected_key(row) or '') == combo_norm:
                            self.rec_cliente_var.set(row)
                            break
                    except Exception:
                        continue

    try:
        self._rec_hist_refrescar_lista_clientes()
    except Exception:
        pass

    try:
        if sel_norm:
            self._rec_docs_refrescar()
            if docs_selected:
                try:
                    self.rec_docs_list.selection_clear(0, 'end')
                except Exception:
                    pass
                for idx, row in enumerate(getattr(self, 'rec_docs_disponibles', []) or []):
                    key = (int(row.get('item_id', 0) or 0), str(row.get('tipo', '') or ''), str(row.get('numero', '') or ''))
                    if key in docs_selected:
                        try:
                            self.rec_docs_list.selection_set(idx)
                        except Exception:
                            pass
    except Exception:
        pass

    target_hist = hist_norm or sel_norm
    try:
        if target_hist:
            self._rec_cargar_historial(sel_norm=target_hist)
        else:
            self._rec_cargar_historial()
        if tree_selected_nums:
            try:
                self.rec_tree.selection_remove(self.rec_tree.selection())
            except Exception:
                pass
            for iid in self.rec_tree.get_children():
                vals = self.rec_tree.item(iid, 'values')
                if vals and str(vals[0]) in tree_selected_nums:
                    try:
                        self.rec_tree.selection_add(iid)
                    except Exception:
                        pass
    except Exception:
        pass

def _rec_filtrar_combo_clientes(self):
    t = self.rec_cli_buscar_var.get()
    modo = self.rec_cli_buscar_por.get()
    clientes = self._ordenar_registros_por_nombre([c for c in self.clientes if self._cliente_match(c, t, modo)])
    vals = []
    key_map = dict(getattr(self, '_cliente_combo_key_map', {}) or {})
    for c in clientes:
        display = f'{c.get("nombre","")} | CUIT: {c.get("cuit","")}'
        vals.append(display)
        try:
            key = self._cli_key_for_record(c, ensure=True)
        except Exception:
            key = solo_digitos(c.get('cuit', '')) or str(c.get('_uid', '') or '').strip()
        if display not in key_map and key:
            key_map[display] = str(key)
    self._cliente_combo_key_map = key_map
    self.rec_combo["values"] = vals

def _rec_limpiar_busqueda(self):
    self.rec_cli_buscar_var.set("")
    self.rec_cli_buscar_por.set("Todos")
    self._rec_refrescar_combo_clientes()

def _rec_docs_eliminar_seleccionados(self):
    """Elimina comprobantes del Resumen del cliente (FACTURA y/o ORDEN/REMITO) desde la pestaña Recibos."""
    if not getattr(self, "rec_sel_norm", ""):
        messagebox.showwarning("Recibos", "Seleccioná un cliente.")
        return
    try:
        sel = list(self.rec_docs_list.curselection())
    except Exception:
        sel = []
    if not sel:
        messagebox.showinfo("Recibos", "Seleccioná uno o más comprobantes de la lista.")
        return

    if not messagebox.askyesno("Eliminar comprobante", "¿Eliminar el/los comprobante(s) seleccionado(s) del Resumen de Cuenta?\n\nEsto los borra de la lista del cliente."):
        return

    try:
        obj = self._res_get_obj(self.rec_sel_norm)
    except Exception:
        return
    items = obj.get("items", []) if isinstance(obj, dict) else []

    # Agrupar por item_id: puede haber 2 comprobantes en el mismo item (Factura + Orden/Remito)
    to_delete = []
    for i in sel:
        try:
            r = self.rec_docs_disponibles[int(i)]
        except Exception:
            continue
        to_delete.append((r.get("item_id"), r.get("tipo")))

    changed = False
    for item_id, tipo in to_delete:
        for it in list(items):
            if it.get("id") != item_id:
                continue
            # si está vinculado a un recibo, pedir confirmación extra
            if it.get("linked_recibo"):
                if not messagebox.askyesno("Comprobante vinculado", f"Este comprobante está vinculado al Recibo N° {it.get('linked_recibo')}.\n\n¿Igual querés eliminarlo del Resumen?"):
                    break
            if str(tipo).upper().startswith("FACTURA"):
                it["factura"] = ""
            else:
                it["orden"] = ""
            # si queda vacío, eliminar item completo
            if not (str(it.get("factura","")).strip() or str(it.get("orden","")).strip()):
                try:
                    items.remove(it)
                except Exception:
                    pass
            changed = True
            break

    if changed:
        obj["items"] = items
        self._save_resumenes()
        self._rec_docs_refrescar()
        if self.res_sel_norm == self.rec_sel_norm:
            self._res_refresh_all()

def _rec_docs_desvincular_por_recibo(self, cuit_norm: str, recibo_num: int):
    """Al eliminar un recibo, libera los comprobantes vinculados para que vuelvan a estar disponibles."""
    cuit_norm = _ctacte_key(cuit_norm)
    if not cuit_norm:
        return
    try:
        obj = self._res_get_obj(cuit_norm)
    except Exception:
        return
    items = obj.get("items", []) if isinstance(obj, dict) else []
    changed = False
    for it in items:
        try:
            pagos = list(it.get("pagos_recibos") or [])
            nuevos = []
            removed = False
            for p in pagos:
                try:
                    if int((p or {}).get("recibo") or (p or {}).get("numero") or 0) == int(recibo_num):
                        removed = True
                        continue
                except Exception:
                    pass
                nuevos.append(p)
            if removed:
                it["pagos_recibos"] = nuevos
                it["monto_pagado"] = _res_item_pagado_monto(it)
                changed = True
            if int(it.get("linked_recibo") or 0) == int(recibo_num):
                it["linked_recibo"] = None
                changed = True
            if str(it.get("paid_by","")).strip().upper() == f"RECIBO:{int(recibo_num)}":
                it["paid_by"] = None
                # Solo se desmarca si ya no queda cubierto por otros pagos parciales.
                if _res_item_pendiente_monto(obj, it) > 0.01:
                    it["paid"] = False
                changed = True
            if _res_item_pendiente_monto(obj, it) <= 0.01 and _res_item_pagado_monto(it) > 0.0:
                it["paid"] = True
            elif str(it.get("paid_by","")).strip().upper().startswith("RECIBO:"):
                it["paid"] = False
        except Exception:
            continue
    if changed:
        try:
            self._res_actualizar_stmts_pagados(cuit_norm, fecha=None)
        except Exception:
            pass
        self._save_resumenes()

def _rec_docs_marcar_vinculados(self, cuit_norm: str, recibo_num: int, seleccion: list):
    """Marca items del Resumen como vinculados a un recibo, para que no vuelvan a aparecer como disponibles."""
    cuit_norm = _ctacte_key(cuit_norm)
    if not cuit_norm or not seleccion:
        return
    try:
        obj = self._res_get_obj(cuit_norm)
    except Exception:
        return
    items = obj.get("items", []) if isinstance(obj, dict) else []
    sel_ids = set()
    for r in (seleccion or []):
        try:
            sel_ids.add(int(r.get("item_id")))
        except Exception:
            pass
    if not sel_ids:
        return
    changed = False
    for it in items:
        try:
            iid = int(it.get("id"))
        except Exception:
            continue
        if iid in sel_ids:
            it["linked_recibo"] = int(recibo_num)
            # también marcamos como pagado si todavía no lo estaba
            if not bool(it.get("paid", False)):
                it["paid"] = True
            it["paid_by"] = f"RECIBO:{int(recibo_num)}"
            changed = True
    if changed:
        try:
            # sin fecha explícita acá; se setea mejor en el guardado del recibo
            self._res_actualizar_stmts_pagados(cuit_norm, fecha=None)
        except Exception:
            pass
        self._save_resumenes()

def _rec_docs_get_seleccionados(self) -> list:
    """Devuelve lista de dicts a guardar en el recibo."""
    out = []
    try:
        sel = list(self.rec_docs_list.curselection())
    except Exception:
        sel = []
    for idx in sel:
        try:
            r = self.rec_docs_disponibles[int(idx)]
        except Exception:
            continue
        out.append({"item_id": r.get("item_id"), "tipo": r.get("tipo"), "numero": r.get("numero")})
    return out

def _rec_docs_refrescar(self):
    """Carga en la lista los comprobantes del Resumen de Cuenta del cliente seleccionado.
    Se arma desde los ítems cargados en Resúmenes (ORDEN/REMITO y/o FACTURA).
    """
    try:
        if not hasattr(self, "rec_docs_list"):
            return
    except Exception:
        return

    self.rec_docs_disponibles = []
    try:
        self.rec_docs_list.delete(0, "end")
    except Exception:
        pass

    if not getattr(self, "rec_sel_norm", ""):
        return

    try:
        obj = self._res_get_obj(self.rec_sel_norm)
    except Exception:
        return

    items = obj.get("items", []) if isinstance(obj, dict) else []
    items = [it for it in list(items or []) if not _res_item_oculto_por_reemplazo(it)]
    # Mostrar primero los NO pagados; luego los pagados (por si quieren asociar igual)
    def _ord_key(it):
        try:
            return (1 if bool(it.get("paid")) else 0, parse_fecha_ddmmyyyy(it.get("fecha","")) or datetime(1900,1,1), int(it.get("id",0)))
        except Exception:
            return (1, datetime(1900,1,1), 0)

    items_sorted = sorted(items, key=_ord_key, reverse=False)

    for it in items_sorted:
        iid = it.get("id")
        fecha = it.get("fecha","")
        monto = float(it.get("monto", 0.0) or 0.0)
        try:
            iva_pct_doc = it.get("iva_pct", obj.get("iva_pct", 0.0))
            iva_pct_doc = float(obj.get("iva_pct", 0.0) if iva_pct_doc in (None, "") else iva_pct_doc)
        except Exception:
            iva_pct_doc = 0.0
        total_doc = float(monto) * (1.0 + (float(iva_pct_doc) / 100.0))
        pagado_parcial = _res_item_pagado_monto(it)
        pendiente_doc = _res_item_pendiente_monto(obj, it)
        paid = bool(it.get("paid", False)) or (pendiente_doc <= 0.01 and pagado_parcial > 0.0)

        # Si está totalmente pagado/vinculado, no vuelve a aparecer como disponible.
        try:
            linked = it.get("linked_recibo")
        except Exception:
            linked = None
        if linked or paid:
            continue

        # Puede venir cualquiera de los dos campos (o ambos)
        orden = (it.get("orden","") or "").strip()
        factura = (it.get("factura","") or "").strip()

        docs = []
        if factura:
            docs.append(("FACTURA", factura))
        if orden:
            docs.append(("ORDEN/REMITO", orden))

        for tipo, numero in docs:
            display = f"{tipo} {numero}  |  {fecha}  |  PENDIENTE $ {fmt_money_es(pendiente_doc)}"
            if pagado_parcial > 0.0:
                display = display + f"  (PARCIAL: pagado $ {fmt_money_es(pagado_parcial)})"
            row = {"item_id": iid, "tipo": tipo, "numero": numero, "fecha": fecha, "monto": monto, "total": pendiente_doc, "total_original": total_doc, "monto_pagado": pagado_parcial, "paid": paid, "display": display}
            self.rec_docs_disponibles.append(row)
            try:
                self.rec_docs_list.insert("end", display)
            except Exception:
                pass

def _rec_on_select_cliente(self, _=None):
    self.rec_sel_norm = _ctacte_key(self._rec_get_selected_key())
    self.rec_pagos_actuales = []
    self._rec_refrescar_pagos_actuales()
    self._rec_cargar_historial()
    if self.res_sel_norm == self.rec_sel_norm:
        self._res_refresh_all()

def _rec_refrescar_campos_cheque(self):
    es_cheque = es_forma_cheque(self.rec_forma.get())
    for w in (self.e_cheque_num, self.e_cheque_banco, self.e_cheque_em, self.e_cheque_vto):
        w.configure(state=("normal" if es_cheque else "disabled"))

def _rec_limpiar_datos_cheque(self):
    self.rec_cheque_num.set("")
    self.rec_cheque_banco.set("")
    self.rec_cheque_emision.set(hoy_str())
    self.rec_cheque_vto.set("")

def _rec_refrescar_pagos_actuales(self):
    self.rec_pagos_tree.delete(*self.rec_pagos_tree.get_children())
    for p in reversed(self.rec_pagos_actuales):
        self.rec_pagos_tree.insert("", "end", values=(p.get("fecha",""), p.get("forma_pago",""), fmt_money_es(float(p.get('monto',0.0))), p.get("detalle","")))
    total = sum(float(p.get("monto",0.0)) for p in self.rec_pagos_actuales)
    self.rec_total_pagos_var.set(fmt_money_es(total))

def _rec_agregar_pago(self):
    if not self.rec_sel_norm:
        messagebox.showwarning("Recibos", "Seleccioná un cliente.")
        return
    try:
        monto = safe_float(self.rec_pago_monto.get())
    except:
        messagebox.showwarning("Recibos", "Monto inválido.")
        return
    if monto <= 0:
        messagebox.showwarning("Recibos", "Monto debe ser mayor a 0.")
        return

    forma = self.rec_forma.get()
    detalle = ""
    if es_forma_cheque(forma):
        num = self.rec_cheque_num.get().strip()
        banco = self.rec_cheque_banco.get().strip()
        fem = self.rec_cheque_emision.get().strip()
        fvt = self.rec_cheque_vto.get().strip()
        if not num or not banco:
            messagebox.showwarning("Recibos", "Completá N° cheque y Banco.")
            return
        if fem and not parse_fecha_ddmmyyyy(fem):
            messagebox.showwarning("Recibos", "Fecha emisión inválida.")
            return
        if fvt and not parse_fecha_ddmmyyyy(fvt):
            messagebox.showwarning("Recibos", "Fecha vencimiento inválida.")
            return
        detalle = f"{forma} {num} - {banco} - Vto {fvt}"
    elif forma == "Transferencia":
        detalle = "Transferencia"
    else:
        detalle = "Efectivo"

    obs = self.rec_pago_obs.get().strip()
    if obs:
        detalle = f"{detalle} | {obs}"

    item = {
        "fecha": (self.rec_pago_fecha.get().strip() or hoy_str()),
        "forma_pago": forma,
        "monto": float(monto),
        "detalle": detalle,
    }
    if es_forma_cheque(forma):
        item["cheque_numero"] = num
        item["cheque_banco"] = banco
        item["cheque_emision"] = fem
        item["cheque_vencimiento"] = fvt
    self.rec_pagos_actuales.append(item)
    self.rec_pago_monto.set("")
    self.rec_pago_obs.set("")
    self._rec_refrescar_pagos_actuales()
    if self.res_sel_norm == self.rec_sel_norm:
        self._res_refresh_all()

def _rec_eliminar_pago_actual(self):
    sel = self.rec_pagos_tree.selection()
    if not sel:
        messagebox.showinfo("Recibos", "Seleccioná un pago para eliminar.")
        return
    idx_view = self.rec_pagos_tree.index(sel[0])
    idx_real = len(self.rec_pagos_actuales) - 1 - idx_view
    if not (0 <= idx_real < len(self.rec_pagos_actuales)):
        return
    self.rec_pagos_actuales.pop(idx_real)
    self._rec_refrescar_pagos_actuales()
    if self.res_sel_norm == self.rec_sel_norm:
        self._res_refresh_all()

def _rec_cargar_historial(self, sel_norm: str | None = None):
    """Carga el historial de recibos en el Treeview.

    Si sel_norm está informado, usa ese CUIT (normalizado). Si no, usa el cliente seleccionado en Recibos.
    Además, guarda el CUIT actualmente mostrado para que Editar/Eliminar funcionen también desde la pestaña Historial.
    """
    self.rec_tree.delete(*self.rec_tree.get_children())

    # determinar cliente a mostrar
    target = None
    try:
        if sel_norm:
            target = _ctacte_key(sel_norm)
    except Exception:
        target = None
    if not target:
        try:
            target = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            target = None
    if not target:
        try:
            target = _ctacte_key(getattr(self, "rec_hist_sel_norm", "") or "")
        except Exception:
            target = None

    # guardar CUIT actual mostrado para acciones (editar/eliminar/imprimir)
    self.rec_tree_sel_norm_current = target

    if not target:
        return

    lista = self._rec_list(target)
    lista_ord = list(reversed(lista)) if self.rec_sort_desc else list(lista)
    for r in lista_ord:
        self.rec_tree.insert("", "end", values=(
            str(r.get("numero","")),
            r.get("fecha",""),
            f"{float(r.get('monto_total',0.0)):.2f}",
            "" if r.get("applied_stmt") is None else str(r.get("applied_stmt")),
            r.get("pdf_path","")
        ))

def _rec_imprimir_seleccionado(self):
    sel_norm = None
    try:
        sel_norm = _ctacte_key(getattr(self, "rec_tree_sel_norm_current", "") or "")
    except Exception:
        sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            sel_norm = None
    if not sel_norm:
        messagebox.showwarning("Imprimir", "Seleccioná un cliente.")
        return
    pdf_path = ""
    sel = self.rec_tree.selection()
    if sel:
        vals = self.rec_tree.item(sel[0], "values")
        pdf_path = vals[4] if len(vals) >= 5 else ""
    else:
        lista = self._rec_list(sel_norm)
        for r in reversed(lista):
            if r.get("pdf_path"):
                pdf_path = r.get("pdf_path")
                break
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path:
        messagebox.showinfo("Imprimir", "No hay PDF para imprimir.")
        return
    self._print_dialog(pdf_path)

def _rec_open_pdf_doubleclick(self, _=None):
    sel = self.rec_tree.selection()
    if not sel:
        return
    pdf_path = self.rec_tree.item(sel[0], "values")[4]
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if pdf_path and os.path.exists(pdf_path):
        abrir_pdf(pdf_path)

def _rec_hist_popup_menu(self, event):
    """Menú contextual en el historial de recibos (clic derecho)."""
    try:
        iid = self.rec_tree.identify_row(event.y)
    except Exception:
        iid = ""
    if iid:
        try:
            cur = set(self.rec_tree.selection())
            if iid not in cur:
                self.rec_tree.selection_set(iid)
            self.rec_tree.focus(iid)
        except Exception:
            pass
    else:
        return

    if not hasattr(self, "_rec_hist_menu") or self._rec_hist_menu is None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Abrir PDF", command=lambda: self._rec_open_pdf_doubleclick(None))
        m.add_command(label="Imprimir", command=self._rec_imprimir_seleccionado)
        m.add_command(label="Enviar...", command=self._rec_enviar_pdf)
        m.add_command(label="Mostrar en carpeta", command=self._rec_mostrar_pdf_en_carpeta)
        m.add_separator()
        m.add_command(label="Eliminar recibo(s)", command=self._rec_eliminar_recibo)
        self._rec_hist_menu = m

    try:
        self._rec_hist_menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            self._rec_hist_menu.grab_release()
        except Exception:
            pass

def _rec__eliminar_recibo_obj(self, sel_norm: str, recibo: dict) -> bool:
    """Elimina un recibo (objeto) y revierte sus efectos. No pide confirmación."""
    try:
        sel_norm = _ctacte_key(sel_norm)
    except Exception:
        return False
    if not sel_norm:
        return False
    r = recibo or {}

    try:
        recibo_num = int(r.get("numero", 0) or 0)
    except Exception:
        recibo_num = 0

    # Buscar cliente (para descripciones de caja / info)
    try:
        cliente = _ctacte_cliente_find(self, sel_norm)
    except Exception:
        cliente = None

    # 1) Eliminar movimientos de CAJA (solo efectivo)
    try:
        efectivo = 0.0
        for it in (r.get("items") or []):
            if str(it.get("forma_pago","")).strip().lower() == "efectivo":
                efectivo += float(it.get("monto", 0.0) or 0.0)

        if efectivo > 0:
            mov_id = r.get("caja_mov_id", None)
            ref_caja = str(r.get("caja_ref") or r.get("ref") or f"RECIBO:{sel_norm}:{recibo_num}").strip()

            if mov_id not in (None, "", 0, "0"):
                try:
                    self._caja_remove_mov(int(mov_id))
                except Exception:
                    try:
                        self._caja_remove_mov(mov_id=mov_id)
                    except Exception:
                        pass

            if ref_caja:
                try:
                    self._caja_remove_mov(ref=ref_caja)
                except Exception:
                    pass

            try:
                if cliente is not None:
                    desc_prefix = f"PAGO DE {cliente.get('nombre','')}".strip()
                    self._caja_remove_mov(ref="", fecha=str(r.get("fecha","") or ""), debe=float(efectivo), desc_prefix=desc_prefix)
            except Exception:
                pass
    except Exception as _e_caja_del:
        # PRO_16 FIX: si nada de lo anterior logró borrar el movimiento de
        # caja del recibo eliminado, antes quedaba en silencio total y la
        # caja podia desincronizarse del recibo sin ningun aviso. Se deja
        # registro para poder detectarlo, sin bloquear el borrado del recibo.
        try:
            log_event('CAJA', 'No se pudo eliminar el movimiento de caja del recibo borrado', detalle=f'{type(_e_caja_del).__name__}: {_e_caja_del}', level='WARNING')
        except Exception:
            pass

    # 2) Eliminar cheques asociados
    try:
        self._cheques_eliminar_por_recibo(sel_norm, recibo_num, r)
    except Exception:
        pass

    # 3) Liberar comprobantes vinculados
    try:
        self._rec_docs_desvincular_por_recibo(sel_norm, recibo_num)
    except Exception:
        pass

    # 4) Revertir impacto al saldo
    try:
        if r.get("applied_stmt") == "RECIBO":
            obj = self._res_get_obj(sel_norm)
            impacto = r.get("saldo_base_impacto", None)
            if impacto in (None, ""):
                impacto = r.get("monto_total", 0.0)
            obj["saldo_base"] = float(obj.get("saldo_base", 0.0)) + float(impacto or 0.0)
            self._save_resumenes()
    except Exception:
        pass

    # 5) Borrar PDF
    try:
        self._safe_delete_file(r.get("pdf_path", ""))
    except Exception:
        pass

    return True

def _rec_guardar_y_pdf(self, do_print: bool = False):
    """Guarda el recibo en segundo plano y mantiene la interfaz receptiva."""
    if bool(getattr(self, "_rec_guardando_en_segundo_plano", False)):
        return
    if not self.rec_sel_norm:
        messagebox.showwarning("Recibos", "Seleccioná un cliente.")
        return
    cliente = _ctacte_cliente_find(self, self.rec_sel_norm)
    if not cliente:
        messagebox.showwarning("Recibos", "No se encontró el cliente.")
        return
    if not self.rec_pagos_actuales:
        messagebox.showinfo("Recibos", "No hay pagos cargados.")
        return

    # Copiar los datos de pantalla antes de iniciar el hilo: el trabajador no
    # debe consultar widgets Tk mientras la interfaz sigue activa.
    try:
        aplicado_sel = self._rec_docs_get_seleccionados()
    except Exception:
        aplicado_sel = []
    sel_norm = str(self.rec_sel_norm or "")
    pagos_snapshot = copy.deepcopy(list(self.rec_pagos_actuales or []))
    try:
        fecha = (self.rec_pago_fecha.get().strip() or hoy_str())
    except Exception:
        fecha = hoy_str()
    try:
        observaciones = self.rec_recibo_obs.get().strip()
    except Exception:
        observaciones = ""
    cliente_snapshot = copy.deepcopy(cliente)
    aplicado_snapshot = copy.deepcopy(aplicado_sel)

    _rec_trace(self, 'antes_servicio_segundo_plano', detalle=f'cliente={sel_norm} | pagos={len(pagos_snapshot)}')
    self._rec_guardando_en_segundo_plano = True
    resultado = {"result": None, "error": None}

    # La ventana y la barra se crean en el hilo principal antes de comenzar
    # el guardado para que se vean incluso si PostgreSQL/PDF tardan.
    progreso = None
    try:
        progreso = tk.Toplevel(self)
        progreso.title("Guardando recibo")
        progreso.transient(self.winfo_toplevel())
        progreso.resizable(False, False)
        progreso.protocol("WM_DELETE_WINDOW", lambda: None)
        marco = ttk.Frame(progreso, padding=16)
        marco.pack(fill="both", expand=True)
        ttk.Label(marco, text="Guardando recibo y generando PDF…").pack(anchor="w", pady=(0, 10))
        barra = ttk.Progressbar(marco, mode="indeterminate", length=340)
        barra.pack(fill="x")
        barra.start(10)
        progreso.update_idletasks()
        # Centrar sobre la ventana principal.
        try:
            progreso.update_idletasks()
            x = self.winfo_rootx() + max(0, (self.winfo_width() - progreso.winfo_width()) // 2)
            y = self.winfo_rooty() + max(0, (self.winfo_height() - progreso.winfo_height()) // 2)
            progreso.geometry(f"+{x}+{y}")
        except Exception:
            pass
    except Exception:
        progreso = None

    def _trabajo_guardar_recibo():
        try:
            resultado["result"] = svc_recibo_guardar(
                self,
                sel_norm=sel_norm,
                cliente=cliente_snapshot,
                pagos_actuales=pagos_snapshot,
                fecha=fecha,
                observaciones=observaciones,
                aplicado_a=aplicado_snapshot,
            )
        except Exception as exc:
            resultado["error"] = exc

    def _finalizar_guardado():
        try:
            if progreso is not None and progreso.winfo_exists():
                try:
                    progreso.destroy()
                except Exception:
                    pass
        finally:
            self._rec_guardando_en_segundo_plano = False

        error = resultado.get("error")
        if error is not None:
            _rec_trace(self, 'error_servicio_segundo_plano', detalle=f'{type(error).__name__}: {error}')
            messagebox.showerror("Recibos", f"No se pudo guardar el recibo:\n{error}", parent=self.winfo_toplevel())
            return

        result = resultado.get("result") or {}
        _rec_trace(self, 'despues_servicio_ok_segundo_plano')
        try:
            new_key = _ctacte_key(result.get("cliente_key", "") or "")
            if new_key:
                old_key = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
                self.rec_sel_norm = new_key
                if _ctacte_key(getattr(self, "res_sel_norm", "") or "") == old_key:
                    self.res_sel_norm = new_key
        except Exception:
            pass

        self.rec_pagos_actuales = []
        try:
            self.rec_recibo_obs.set("")
        except Exception:
            pass
        _rec_trace(self, 'antes_refrescar_pagos')
        self._rec_refrescar_pagos_actuales()
        _rec_trace(self, 'despues_refrescar_pagos')
        self._rec_cargar_historial()
        _rec_trace(self, 'despues_cargar_historial')
        self._rec_docs_refrescar()
        _rec_trace(self, 'despues_refrescar_docs')
        if self.res_sel_norm == self.rec_sel_norm:
            self._res_refresh_all()
            _rec_trace(self, 'despues_refresh_all')

        warnings = result.get('warnings') or []
        for warning in warnings:
            messagebox.showwarning("CHEQUES.xlsx", warning, parent=self.winfo_toplevel())

        ruta_pdf = result.get('ruta_pdf', '')
        _rec_trace(self, 'despues_guardado_segundo_plano', detalle=str(ruta_pdf))
        if do_print:
            if ruta_pdf:
                ok = imprimir_pdf(ruta_pdf)
                if not ok:
                    messagebox.showwarning("Imprimir", "No se pudo imprimir automáticamente. Podés abrir el PDF desde el historial e imprimirlo manualmente.")
            return
        if messagebox.askyesno("Imprimir", "PDF generado. ¿Querés imprimir el recibo ahora?", parent=self.winfo_toplevel()):
            ok = imprimir_pdf(ruta_pdf)
            if not ok:
                messagebox.showwarning("Imprimir", "No se pudo imprimir automáticamente. Podés abrir el PDF desde el historial e imprimirlo manualmente.")

    def _vigilar_trabajo():
        hilo = getattr(self, "_rec_hilo_guardado", None)
        if hilo is not None and hilo.is_alive():
            try:
                self.after(100, _vigilar_trabajo)
            except Exception:
                pass
            return
        _finalizar_guardado()

    try:
        hilo = threading.Thread(target=_trabajo_guardar_recibo, name="VARITAMBO-guardar-recibo", daemon=True)
        self._rec_hilo_guardado = hilo
        hilo.start()
        self.after(100, _vigilar_trabajo)
    except Exception as exc:
        self._rec_guardando_en_segundo_plano = False
        try:
            if progreso is not None and progreso.winfo_exists():
                progreso.destroy()
        except Exception:
            pass
        messagebox.showerror("Recibos", f"No se pudo iniciar el guardado en segundo plano:\n{exc}")


def _rec_eliminar_recibo(self):
    """Elimina uno o varios recibos seleccionados del historial (Treeview), con confirmación única."""
    sel_norm = None
    try:
        sel_norm = _ctacte_key(getattr(self, "rec_tree_sel_norm_current", "") or "")
    except Exception:
        sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            sel_norm = None
    if not sel_norm:
        messagebox.showwarning("Recibos", "Seleccioná un cliente.")
        return

    sel = list(self.rec_tree.selection()) if hasattr(self, "rec_tree") else []
    if not sel:
        messagebox.showinfo("Recibos", "Seleccioná uno o más recibos del historial.")
        return

    nums = []
    for iid in sel:
        try:
            vals = self.rec_tree.item(iid, "values")
            if vals and vals[0] != "":
                nums.append(int(str(vals[0])))
        except Exception:
            continue
    nums = [n for n in nums if n > 0]
    if not nums:
        messagebox.showinfo("Recibos", "No se pudo identificar el/los recibo(s) seleccionados.")
        return

    seen = set()
    nums_u = []
    for n in nums:
        if n not in seen:
            seen.add(n)
            nums_u.append(n)

    if len(nums_u) == 1:
        msg = "¿Eliminar este recibo definitivamente? (también borra el PDF y revierte Caja/Cheques/Comprobantes)"
    else:
        msg = f"¿Eliminar {len(nums_u)} recibos seleccionados definitivamente?\n\nEsto también borra los PDF y revierte Caja/Cheques/Comprobantes."

    if not messagebox.askyesno("Eliminar recibo(s)", msg):
        return

    try:
        result = svc_recibo_eliminar(self, sel_norm=sel_norm, recibo_nums=nums_u)
    except Exception as e:
        messagebox.showerror("Recibos", f"No se pudo eliminar el/los recibo(s):\n{e}")
        return

    deleted = int(result.get('deleted', 0) or 0)
    if not deleted:
        messagebox.showinfo("Recibos", "No se encontraron recibos para eliminar.")
        return

    self._rec_cargar_historial(sel_norm=sel_norm)
    self._rec_docs_refrescar()
    if getattr(self, "res_sel_norm", None) == sel_norm:
        try:
            self._res_refresh_all()
        except Exception:
            pass

    messagebox.showinfo("Recibos", f"Listo. Se eliminaron {deleted} recibo(s) y se revirtieron sus pagos / comprobantes.")

def _rec_editar_recibo(self):
    sel_norm = None
    try:
        sel_norm = _ctacte_key(getattr(self, "rec_tree_sel_norm_current", "") or "")
    except Exception:
        sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            sel_norm = None
    if not sel_norm:
        messagebox.showwarning("Recibos", "Seleccioná un cliente.")
        return
    sel = self.rec_tree.selection()
    if not sel:
        messagebox.showinfo("Recibos", "Seleccioná un recibo del historial.")
        return
    idx_view = self.rec_tree.index(sel[0])
    lista = self._rec_list(sel_norm)
    idx_real = len(lista) - 1 - idx_view if self.rec_sort_desc else idx_view
    if not (0 <= idx_real < len(lista)):
        return
    recibo = lista[idx_real]
    draft = copy.deepcopy(recibo)

    dlg = tk.Toplevel(self)
    dlg.title(f"Editar pago (Recibo N° {recibo.get('numero')})")
    dlg.geometry("980x520")

    fecha_var = tk.StringVar(value=str(draft.get("fecha","")))
    obs_var = tk.StringVar(value=str(draft.get("observaciones","")))

    tk.Label(dlg, text="Fecha (dd/mm/aaaa):").pack(anchor="w", padx=10, pady=(10,2))
    tk.Entry(dlg, textvariable=fecha_var, width=20).pack(anchor="w", padx=10)
    tk.Button(dlg, text="📅", command=lambda: self._open_date_picker(fecha_var)).pack(anchor="w", padx=10, pady=(2,6))

    tk.Label(dlg, text="Observaciones:").pack(anchor="w", padx=10, pady=(10,2))
    tk.Entry(dlg, textvariable=obs_var, width=80).pack(anchor="w", padx=10)

    box = tk.Frame(dlg)
    box.pack(fill="both", expand=True, padx=10, pady=10)

    tree = ttk.Treeview(box, columns=("fecha","forma","monto","detalle"), show="headings")
    for col, txt_, w in [("fecha","FECHA",110),("forma","FORMA",140),("monto","MONTO",120),("detalle","DETALLE",520)]:
        tree.heading(col, text=txt_)
        tree.column(col, width=w)
    vsb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    def refresh_tree():
        tree.delete(*tree.get_children())
        for it in draft.get("items", []):
            tree.insert("", "end", values=(it.get("fecha",""), it.get("forma_pago",""), f"{float(it.get('monto',0.0)):.2f}", it.get("detalle","")))

    refresh_tree()

    btns = tk.Frame(dlg)
    btns.pack(fill="x", padx=10, pady=(0,10))

    def add_line():
        f = askstring_modal("Pago", "Forma (Efectivo/Transferencia/Cheque):", parent=dlg) or "Efectivo"
        det = askstring_modal("Pago", "Detalle:", parent=dlg) or ""
        m = askstring_modal("Pago", "Monto:", parent=dlg) or "0"
        try:
            mv = safe_float(m)
        except Exception:
            messagebox.showwarning("Pago", "Monto inválido.", parent=dlg)
            return
        draft.setdefault("items", []).append({"fecha": fecha_var.get().strip() or hoy_str(), "forma_pago": f.strip(), "monto": float(mv), "detalle": det.strip()})
        refresh_tree()

    def edit_line():
        sel2 = tree.selection()
        if not sel2:
            return
        i = tree.index(sel2[0])
        items = draft.get("items", [])
        if not (0 <= i < len(items)):
            return
        it = items[i]
        f = askstring_modal("Pago", "Forma:", initialvalue=str(it.get("forma_pago","")), parent=dlg) or it.get("forma_pago","")
        det = askstring_modal("Pago", "Detalle:", initialvalue=str(it.get("detalle","")), parent=dlg) or it.get("detalle","")
        m = askstring_modal("Pago", "Monto:", initialvalue=str(it.get("monto","")), parent=dlg) or str(it.get("monto",""))
        try:
            mv = safe_float(m)
        except Exception:
            messagebox.showwarning("Pago", "Monto inválido.", parent=dlg)
            return
        it["fecha"] = fecha_var.get().strip() or it.get("fecha","")
        it["forma_pago"] = f.strip()
        it["detalle"] = det.strip()
        it["monto"] = float(mv)
        refresh_tree()

    def del_line():
        sel2 = tree.selection()
        if not sel2:
            return
        i = tree.index(sel2[0])
        items = draft.get("items", [])
        if not (0 <= i < len(items)):
            return
        items.pop(i)
        draft["items"] = items
        refresh_tree()

    tk.Button(btns, text="Agregar línea", command=add_line).pack(side="left", padx=2)
    tk.Button(btns, text="Editar línea", command=edit_line).pack(side="left", padx=2)
    tk.Button(btns, text="Eliminar línea", command=del_line).pack(side="left", padx=2)

    def save_and_close():
        f = fecha_var.get().strip()
        if f and not parse_fecha_ddmmyyyy(f):
            messagebox.showwarning("Pago", "Fecha inválida.", parent=dlg)
            return

        try:
            result = svc_recibo_editar(
                self,
                sel_norm=sel_norm,
                recibo_num=int(recibo.get('numero', 0) or 0),
                fecha=f or draft.get('fecha', ''),
                observaciones=obs_var.get().strip(),
                items=draft.get('items', []),
            )
        except Exception as e:
            try:
                import traceback
                log_event('RECIBOS_TRACE', 'editar_error', detalle=traceback.format_exc())
            except Exception:
                pass
            messagebox.showerror("Pago", f"No se pudo guardar el recibo:\n{e}", parent=dlg)
            return

        _rec_trace(self, 'editar_antes_warnings')
        warnings = result.get('warnings') or []
        for warning in warnings:
            messagebox.showwarning("CHEQUES.xlsx", warning, parent=dlg)

        self._rec_cargar_historial(sel_norm=sel_norm)
        self._rec_docs_refrescar()
        if getattr(self, "res_sel_norm", None) == sel_norm:
            self._res_refresh_all()
        dlg.destroy()

    tk.Button(btns, text="Guardar cambios", command=save_and_close).pack(side="right", padx=2)
    tk.Button(btns, text="Cancelar", command=dlg.destroy).pack(side="right", padx=6)

def _rec_reimprimir_pdf(self):
    sel = self.rec_tree.selection()
    if not sel:
        return
    pdf_path = self.rec_tree.item(sel[0], "values")[4]
    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if pdf_path and os.path.exists(pdf_path):
        abrir_pdf(pdf_path)

def _res_eliminar_stmt(self):
    self.res_sel_norm = _res_get_selected_key(self)
    if not self.res_sel_norm:
        messagebox.showwarning("Eliminar", "Seleccioná un cliente.")
        return
    sel = self.res_pdfs_tree.selection()
    if not sel:
        messagebox.showinfo("Eliminar", "Seleccioná un resumen del historial.")
        return
    try:
        stmt_num = int(self.res_pdfs_tree.item(sel[0], "values")[0])
    except Exception:
        messagebox.showwarning("Eliminar", "No se pudo identificar el resumen seleccionado.")
        return

    preview = svc_resumen_delete_preview(self, sel_norm=self.res_sel_norm, stmt_num=stmt_num)
    if not preview:
        messagebox.showwarning("Eliminar", "No se encontró el resumen.")
        return

    kind = str(preview.get('kind', 'RESUMEN')).upper()

    msg = "¿Eliminar este resumen definitivamente?\n\nTambién se borrará el PDF guardado."
    if kind == "RESUMEN":
        msg += "\n\nAl eliminar un resumen de cuenta:"
        msg += "\n- se eliminarán automáticamente los ítems incluidos en ese resumen"
        msg += "\n- el saldo de la cuenta se recalculará aunque existan resúmenes más nuevos"
    if not messagebox.askyesno("Eliminar resumen", msg):
        return

    try:
        result = svc_resumen_eliminar(self, sel_norm=self.res_sel_norm, stmt_num=stmt_num)
    except Exception as e:
        messagebox.showerror("Eliminar", f"No se pudo eliminar el resumen:\n{e}")
        return

    self._res_refresh_all()
    if str(result.get('kind', kind)).upper() == 'RESUMEN':
        messagebox.showinfo("Eliminar", "Resumen eliminado. Se borraron los ítems relacionados y el saldo de la cuenta fue recalculado.")
    else:
        messagebox.showinfo("Eliminar", "Resumen eliminado del historial.")

def _rec_enviar_pdf(self):
    """Enviar el PDF del recibo seleccionado (historial o último generado)."""
    # Determinar cliente actual según la vista (Nuevo recibo / Historial)
    sel_norm = None
    try:
        sel_norm = _ctacte_key(getattr(self, "rec_tree_sel_norm_current", "") or "")
    except Exception:
        sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_hist_sel_norm", "") or "")
        except Exception:
            sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            sel_norm = None

    if not sel_norm:
        messagebox.showwarning("Enviar", "Seleccioná un cliente.")
        return

    # Si hay selección en el historial, enviar ese PDF
    sel = self.rec_tree.selection() if hasattr(self, "rec_tree") else []
    pdf_path = ""
    if sel:
        vals = self.rec_tree.item(sel[0], "values")
        pdf_path = vals[4] if vals and len(vals) >= 5 else ""
    else:
        # Si no hay selección, usar el último recibo con PDF de ese cliente
        try:
            lista = self._rec_list(sel_norm)
        except Exception:
            lista = []
        for r in reversed(lista):
            if r.get("pdf_path"):
                pdf_path = r.get("pdf_path")
                break

    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path or not os.path.exists(pdf_path):
        messagebox.showwarning("Enviar", "No se encontró el PDF del recibo.")
        return

    c = _ctacte_cliente_find(self, sel_norm)
    default_email = (c or {}).get("email", "")
    default_phone = (c or {}).get("telefono", "")
    self._send_dialog_pdf(pdf_path=pdf_path, default_email=default_email, default_phone=default_phone, title="Enviar recibo", categoria="recibo", pendiente=False)

def _rec_mostrar_pdf_en_carpeta(self):
    """Abre el Explorador de Windows con el PDF del recibo seleccionado ya marcado."""
    sel_norm = None
    try:
        sel_norm = _ctacte_key(getattr(self, "rec_tree_sel_norm_current", "") or "")
    except Exception:
        sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_hist_sel_norm", "") or "")
        except Exception:
            sel_norm = None
    if not sel_norm:
        try:
            sel_norm = _ctacte_key(getattr(self, "rec_sel_norm", "") or "")
        except Exception:
            sel_norm = None

    if not sel_norm:
        messagebox.showwarning("PDF", "Seleccioná un cliente.")
        return

    sel = self.rec_tree.selection() if hasattr(self, "rec_tree") else []
    pdf_path = ""
    if sel:
        vals = self.rec_tree.item(sel[0], "values")
        pdf_path = vals[4] if vals and len(vals) >= 5 else ""
    else:
        try:
            lista = self._rec_list(sel_norm)
        except Exception:
            lista = []
        for r in reversed(lista):
            if r.get("pdf_path"):
                pdf_path = r.get("pdf_path")
                break

    pdf_path = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=True)
    if not pdf_path or not os.path.exists(pdf_path):
        messagebox.showwarning("PDF", "No se encontró el PDF del recibo.")
        return

    self._open_explorer_select(pdf_path)


def _res_stmt_num_int_v119im(stmt: dict) -> int:
    try:
        return int((stmt or {}).get('num', 0) or 0)
    except Exception:
        return 0


def _res_original_carry_map_v119im(stmts: list[dict]) -> dict[int, float]:
    """Conserva ajustes/carry originales entre resúmenes al recalcular importes."""
    carry_map: dict[int, float] = {}
    prev_total = 0.0
    for st in sorted(list(stmts or []), key=_res_stmt_num_int_v119im):
        try:
            if str((st or {}).get('kind', 'RESUMEN')).upper() != 'RESUMEN':
                continue
            num = _res_stmt_num_int_v119im(st)
            saldo_prev = float((st or {}).get('saldo_pend_anterior', 0.0) or 0.0)
            carry_map[num] = float(saldo_prev - prev_total)
            prev_total = float((st or {}).get('total', 0.0) or 0.0)
        except Exception:
            continue
    return carry_map


def _res_recibos_totales_stmt_v119im(self, cuit_norm: str, stmt_num: int) -> tuple[list[int], float]:
    nums: list[int] = []
    total = 0.0
    try:
        recs = list(self._rec_list(cuit_norm) or [])
    except Exception:
        recs = []
    for r in recs:
        try:
            if int((r or {}).get('applied_stmt', 0) or 0) != int(stmt_num):
                continue
        except Exception:
            continue
        try:
            n = int((r or {}).get('numero', 0) or 0)
            if n:
                nums.append(n)
        except Exception:
            pass
        try:
            total += float((r or {}).get('monto_total', 0.0) or 0.0)
        except Exception:
            pass
    return nums, float(total)


def _res_recalcular_resumenes_por_items_v119im(self, cuit_norm: str) -> bool:
    """Recalcula totales/saldos de resúmenes ya generados usando los ítems actuales.

    Corrige el caso en que se modifica un ítem ya incluido en un resumen
    (por ejemplo cambio de IVA de remito/orden/factura): el ítem cambiaba,
    pero el total del resumen y el saldo pendiente seguían con los importes anteriores.
    """
    cuit_norm = _ctacte_key(cuit_norm)
    if not cuit_norm:
        return False
    obj = self._res_get_obj(cuit_norm)
    stmts = list(obj.get('stmts', []) or [])
    if not stmts:
        return False

    carry_map = _res_original_carry_map_v119im(stmts)

    items_by_id: dict[int, dict] = {}
    for it in list(obj.get('items', []) or []):
        if _res_item_oculto_por_reemplazo(it):
            continue
        try:
            items_by_id[int((it or {}).get('id'))] = it
        except Exception:
            continue

    resumenes = [s for s in stmts if str((s or {}).get('kind', 'RESUMEN')).upper() == 'RESUMEN']
    resumenes.sort(key=_res_stmt_num_int_v119im)
    if not resumenes:
        return False

    running_total = 0.0
    changed = False
    for st in resumenes:
        num = _res_stmt_num_int_v119im(st)
        if not num:
            continue

        ids: list[int] = []
        seen: set[int] = set()
        # Mantener los item_ids originales, pero también rescatar ítems con stmt_num
        # por si alguna versión vieja no guardó la lista completa.
        for raw_id in list((st or {}).get('item_ids', []) or []):
            try:
                iid = int(raw_id)
            except Exception:
                continue
            if iid in items_by_id and iid not in seen:
                ids.append(iid)
                seen.add(iid)
        for iid, it in items_by_id.items():
            try:
                if int((it or {}).get('stmt_num') or 0) == int(num) and iid not in seen:
                    ids.append(iid)
                    seen.add(iid)
            except Exception:
                continue

        sum_items = 0.0
        sum_iva = 0.0
        for iid in ids:
            it = items_by_id.get(iid) or {}
            try:
                monto = float(it.get('monto', 0.0) or 0.0)
            except Exception:
                monto = 0.0
            try:
                iva_pct = float(it.get('iva_pct', obj.get('iva_pct', 0.0)) or 0.0)
            except Exception:
                iva_pct = 0.0
            sum_items += monto
            sum_iva += monto * (iva_pct / 100.0)

        recibo_nums, sum_recibos = _res_recibos_totales_stmt_v119im(self, cuit_norm, num)
        saldo_pend_anterior = float(running_total + float(carry_map.get(num, 0.0) or 0.0))
        subtotal = float(saldo_pend_anterior + sum_items)
        total = float(subtotal + sum_iva - sum_recibos)

        nuevos = {
            'item_ids': list(ids),
            'recibo_nums': list(recibo_nums),
            'saldo_pend_anterior': float(saldo_pend_anterior),
            'sum_items': float(sum_items),
            'sum_recibos': float(sum_recibos),
            'subtotal': float(subtotal),
            'iva': float(sum_iva),
            'total': float(total),
        }
        for k, v in nuevos.items():
            try:
                if st.get(k) != v:
                    st[k] = v
                    changed = True
            except Exception:
                st[k] = v
                changed = True
        running_total = float(total)

    # Mantener snapshots de saldo pendiente coherentes con el último resumen recalculado.
    prev_total = 0.0
    for st in sorted(stmts, key=_res_stmt_num_int_v119im):
        kind = str((st or {}).get('kind', 'RESUMEN')).upper()
        if kind == 'RESUMEN':
            try:
                prev_total = float((st or {}).get('total', 0.0) or 0.0)
            except Exception:
                prev_total = 0.0
            continue
        if kind == 'SALDO_PEND':
            for k, v in {
                'saldo_pend_anterior': float(prev_total),
                'sum_items': 0.0,
                'sum_recibos': 0.0,
                'subtotal': float(prev_total),
                'iva': 0.0,
                'total': float(prev_total),
            }.items():
                if st.get(k) != v:
                    st[k] = v
                    changed = True

    try:
        updater = getattr(self, '_res_actualizar_stmts_pagados', None)
        if callable(updater):
            updater(cuit_norm, fecha=None)
    except Exception:
        pass
    return bool(changed)



# ====================== PRO_16 FIX V119IN RESUMENES PDF AUTO REGENERACION ======================
def _res_autopdf_log_v119in(title: str, detail: str = '') -> None:
    try:
        import gv_core_config as _cfg
        base_dir = getattr(_cfg, 'BASE_DIR', '') or os.getcwd()
    except Exception:
        base_dir = os.getcwd()
    try:
        log_dir = os.path.join(base_dir, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        path = os.path.join(log_dir, 'resumen_pdf_auto_v119in.txt')
        with open(path, 'a', encoding='utf-8') as fh:
            fh.write(f"\n{'='*90}\n{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {str(title or '').strip()}\n")
            if detail:
                fh.write(str(detail) + '\n')
    except Exception:
        pass


def _res_stmt_items_recibos_for_pdf_v119in(self, cuit_norm: str, stmt_num: int) -> dict | None:
    """Arma un snapshot para regenerar un PDF de resumen sin tocar Tkinter desde el hilo."""
    cuit_norm = _ctacte_key(cuit_norm)
    try:
        stmt_num = int(stmt_num or 0)
    except Exception:
        stmt_num = 0
    if not cuit_norm or not stmt_num:
        return None
    try:
        cliente = _ctacte_cliente_find(self, cuit_norm) or {}
        if not isinstance(cliente, dict) or not cliente:
            return None
        obj = self._res_get_obj(cuit_norm)
        stmts = list(obj.get('stmts', []) or [])
        stmt = None
        for raw in stmts:
            try:
                if int((raw or {}).get('num', 0) or 0) == stmt_num and str((raw or {}).get('kind', 'RESUMEN')).upper() == 'RESUMEN':
                    stmt = raw
                    break
            except Exception:
                continue
        if not isinstance(stmt, dict):
            return None

        items_all = list(obj.get('items', []) or [])
        items_by_id: dict[int, dict] = {}
        for it in items_all:
            try:
                items_by_id[int((it or {}).get('id', 0) or 0)] = it
            except Exception:
                continue

        ids: list[int] = []
        seen: set[int] = set()
        for raw_id in list((stmt or {}).get('item_ids', []) or []):
            try:
                iid = int(raw_id)
            except Exception:
                continue
            if iid in items_by_id and iid not in seen:
                ids.append(iid)
                seen.add(iid)
        for it in items_all:
            try:
                iid = int((it or {}).get('id', 0) or 0)
                if int((it or {}).get('stmt_num') or 0) == stmt_num and iid and iid not in seen:
                    ids.append(iid)
                    seen.add(iid)
            except Exception:
                continue

        items = [copy.deepcopy(items_by_id[iid]) for iid in ids if iid in items_by_id]
        recibos = []
        try:
            rec_list = list(self._rec_list(cuit_norm) or [])
        except Exception:
            rec_list = []
        recibo_nums = set()
        for n in list((stmt or {}).get('recibo_nums', []) or []):
            try:
                recibo_nums.add(int(n))
            except Exception:
                continue
        for r in rec_list:
            try:
                applied = int((r or {}).get('applied_stmt') or 0) == stmt_num
            except Exception:
                applied = False
            try:
                by_num = int((r or {}).get('numero') or 0) in recibo_nums
            except Exception:
                by_num = False
            if applied or by_num:
                recibos.append(copy.deepcopy(r))

        return {
            'cuit_norm': cuit_norm,
            'stmt_num': stmt_num,
            'cliente': copy.deepcopy(cliente),
            'stmt': copy.deepcopy(stmt),
            'items': items,
            'recibos': recibos,
            'old_pdf_path': str((stmt or {}).get('pdf_path', '') or ''),
        }
    except Exception as exc:
        _res_autopdf_log_v119in('PREPARAR_SNAPSHOT_ERROR', f'{type(exc).__name__}: {exc}\n{traceback.format_exc()}')
        return None


def _res_preparar_pdfs_afectados_v119in(self, cuit_norm: str, desde_stmt_num: int) -> list[dict]:
    cuit_norm = _ctacte_key(cuit_norm)
    try:
        desde_stmt_num = int(desde_stmt_num or 0)
    except Exception:
        desde_stmt_num = 0
    if not cuit_norm or not desde_stmt_num:
        return []
    try:
        obj = self._res_get_obj(cuit_norm)
        nums = []
        for st in list(obj.get('stmts', []) or []):
            try:
                if str((st or {}).get('kind', 'RESUMEN')).upper() != 'RESUMEN':
                    continue
                num = int((st or {}).get('num', 0) or 0)
                if num >= desde_stmt_num:
                    nums.append(num)
            except Exception:
                continue
        packs = []
        for num in sorted(set(nums)):
            pack = _res_stmt_items_recibos_for_pdf_v119in(self, cuit_norm, num)
            if pack:
                packs.append(pack)
        return packs
    except Exception as exc:
        _res_autopdf_log_v119in('PREPARAR_AFECTADOS_ERROR', f'{type(exc).__name__}: {exc}\n{traceback.format_exc()}')
        return []


def _res_regenerar_pdfs_stmts_async_v119in(self, cuit_norm: str, desde_stmt_num: int) -> None:
    """Regenera en segundo plano los PDF de resúmenes afectados por un ítem modificado.

    La generación del PDF corre en hilo de fondo. La actualización liviana de pdf_path
    y el refresco visual se devuelven al hilo Tk con after(0), para no bloquear la edición.
    """
    cuit_norm = _ctacte_key(cuit_norm)
    try:
        desde_stmt_num = int(desde_stmt_num or 0)
    except Exception:
        desde_stmt_num = 0
    if not cuit_norm or not desde_stmt_num:
        return

    packs = _res_preparar_pdfs_afectados_v119in(self, cuit_norm, desde_stmt_num)
    if not packs:
        return

    key = f'{cuit_norm}:{desde_stmt_num}'
    try:
        running = getattr(self, '_res_pdf_auto_jobs_v119in', None)
        if not isinstance(running, set):
            running = set()
            setattr(self, '_res_pdf_auto_jobs_v119in', running)
        if key in running:
            _res_autopdf_log_v119in('JOB_YA_EN_CURSO', f'cliente={cuit_norm} desde_stmt={desde_stmt_num}')
            return
        running.add(key)
    except Exception:
        running = set()

    _res_autopdf_log_v119in('JOB_INICIO', f'cliente={cuit_norm} desde_stmt={desde_stmt_num} resumenes={len(packs)}')

    def _worker():
        resultados: list[dict] = []
        errores: list[str] = []
        try:
            for pack in packs:
                num = int(pack.get('stmt_num') or 0)
                try:
                    # Usar snapshots ya recalculados; no consultar widgets ni variables Tk.
                    new_path = self._generar_pdf_resumen(
                        copy.deepcopy(pack.get('cliente') or {}),
                        copy.deepcopy(pack.get('stmt') or {}),
                        copy.deepcopy(pack.get('items') or []),
                        copy.deepcopy(pack.get('recibos') or []),
                    )
                    resultados.append({
                        'stmt_num': num,
                        'new_pdf_path': str(new_path or ''),
                        'old_pdf_path': str(pack.get('old_pdf_path') or ''),
                    })
                    _res_autopdf_log_v119in('PDF_REGENERADO', f'cliente={cuit_norm} resumen={num} pdf={new_path}')
                except BaseException as exc:
                    errores.append(f'Resumen {num}: {type(exc).__name__}: {exc}')
                    _res_autopdf_log_v119in('PDF_REGENERAR_ERROR', f'cliente={cuit_norm} resumen={num}\n{type(exc).__name__}: {exc}\n{traceback.format_exc()}')
        finally:
            def _apply():
                try:
                    changed = False
                    obj = self._res_get_obj(cuit_norm)
                    stmts = list(obj.get('stmts', []) or [])
                    now_txt = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    for row in resultados:
                        try:
                            num = int(row.get('stmt_num') or 0)
                        except Exception:
                            num = 0
                        new_pdf = str(row.get('new_pdf_path') or '').strip()
                        if not num or not new_pdf:
                            continue
                        for st in stmts:
                            try:
                                if int((st or {}).get('num', 0) or 0) == num and str((st or {}).get('kind', 'RESUMEN')).upper() == 'RESUMEN':
                                    if st.get('pdf_path') != new_pdf:
                                        st['pdf_path'] = new_pdf
                                        changed = True
                                    st['pdf_regenerado_at_v119in'] = now_txt
                                    st['pdf_regenerado_motivo_v119in'] = 'Ítem de resumen modificado'
                                    changed = True
                                    break
                            except Exception:
                                continue
                    if changed:
                        try:
                            self._save_resumenes()
                        except Exception as exc:
                            _res_autopdf_log_v119in('GUARDAR_RUTA_ERROR', f'{type(exc).__name__}: {exc}\n{traceback.format_exc()}')
                    # Recién después de guardar exitosamente intentamos quitar PDFs viejos distintos.
                    for row in resultados:
                        old_pdf = str(row.get('old_pdf_path') or '').strip()
                        new_pdf = str(row.get('new_pdf_path') or '').strip()
                        if old_pdf and new_pdf and os.path.normcase(os.path.abspath(old_pdf)) != os.path.normcase(os.path.abspath(new_pdf)):
                            try:
                                deleter = getattr(self, '_safe_delete_file', None)
                                if callable(deleter):
                                    deleter(old_pdf)
                            except Exception:
                                pass
                    try:
                        if _ctacte_key(getattr(self, 'res_sel_norm', '') or '') == cuit_norm:
                            self._res_cargar_pdfs()
                            self._res_refresh_totals()
                    except Exception:
                        pass
                    if errores:
                        _res_autopdf_log_v119in('JOB_FIN_CON_ERRORES', '\n'.join(errores))
                    else:
                        _res_autopdf_log_v119in('JOB_FIN_OK', f'cliente={cuit_norm} desde_stmt={desde_stmt_num} regenerados={len(resultados)}')
                finally:
                    try:
                        running = getattr(self, '_res_pdf_auto_jobs_v119in', None)
                        if isinstance(running, set):
                            running.discard(key)
                    except Exception:
                        pass
            try:
                self.after(0, _apply)
            except Exception:
                _apply()

    try:
        th = threading.Thread(target=_worker, name=f'V119INResumenPDF-{cuit_norm}-{desde_stmt_num}', daemon=True)
        th.start()
    except Exception as exc:
        try:
            running.discard(key)
        except Exception:
            pass
        _res_autopdf_log_v119in('THREAD_START_ERROR', f'{type(exc).__name__}: {exc}\n{traceback.format_exc()}')
# ====================== FIN PRO_16 FIX V119IN RESUMENES PDF AUTO REGENERACION ======================



# ====================== PRO_16 FIX V119JA RESUMENES BLOQUEO PERIODO ESTRICTO ======================
def _res_v119ja_log(self, evento: str, detalle: str = ''):
    try:
        import gv_core_config as _cfg
        base_dir = getattr(_cfg, 'BASE_DIR', '') or os.getcwd()
    except Exception:
        base_dir = os.getcwd()
    try:
        log_dir = os.path.join(base_dir, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        with open(os.path.join(log_dir, 'resumenes_periodo_cerrado_v119ja.txt'), 'a', encoding='utf-8', errors='replace') as fh:
            fh.write(datetime.now().strftime('%Y-%m-%d %H:%M:%S') + ' | ' + str(evento or '') + ' | ' + str(detalle or '') + '\n')
    except Exception:
        pass
    try:
        log_event('RESUMENES', 'V119JA_' + str(evento or ''), detalle=str(detalle or ''))
    except Exception:
        pass


def _res_v119ja_normalizar_periodo(valor) -> str:
    txt = str(valor or '').strip()
    if not txt:
        return ''
    try:
        d = parse_fecha_ddmmyyyy(txt)
        if d:
            return d.strftime('%Y-%m')
    except Exception:
        pass
    try:
        import re as _re
        m = _re.match(r'^(\d{4})[-/](\d{1,2})$', txt)
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12:
                return f'{y:04d}-{mo:02d}'
        m = _re.match(r'^(\d{1,2})[-/](\d{4})$', txt)
        if m:
            mo, y = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12:
                return f'{y:04d}-{mo:02d}'
    except Exception:
        pass
    for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d', '%Y/%m/%d'):
        try:
            return datetime.strptime(txt, fmt).strftime('%Y-%m')
        except Exception:
            pass
    return ''


def _res_v119ja_periodos_cerrados(self) -> set[str]:
    data = getattr(self, 'seguridad_operativa', None)
    if not isinstance(data, dict):
        try:
            loader = getattr(self, '_repo_load_seguridad_operativa', None)
            data = loader() if callable(loader) else self._repo_load_collection('seguridad_operativa', None)
        except Exception:
            data = {}
    try:
        store = (data or {}).get('cierres_periodo_v119j') or {}
        out = set()
        for row in list(store.get('periodos') or []):
            if not isinstance(row, dict):
                continue
            estado = str(row.get('estado') or 'cerrado').strip().lower()
            if estado not in ('cerrado', 'bloqueado', 'closed', 'activo'):
                continue
            ym = _res_v119ja_normalizar_periodo(row.get('periodo') or row.get('ym'))
            if ym:
                out.add(ym)
        return out
    except Exception:
        return set()


def _res_v119ja_periodo_legible(ym: str) -> str:
    ym = _res_v119ja_normalizar_periodo(ym)
    if not ym:
        return ''
    try:
        y, m = ym.split('-', 1)
        nombres = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre']
        return f'{nombres[int(m)-1].capitalize()} {y}'
    except Exception:
        return ym


def _res_v119ja_es_admin(self) -> bool:
    try:
        u = getattr(self, 'usuario_actual', None) or {}
        rol = str((u or {}).get('rol') or '').strip().lower()
        if 'admin' in rol or 'administrador' in rol:
            return True
    except Exception:
        pass
    try:
        permiso = getattr(self, '_pro11b_tiene_permiso', None)
        return bool(permiso('administrar_usuarios', mostrar=False)) if callable(permiso) else False
    except Exception:
        return False


def _res_v119ja_autorizar_cambio_periodo_cerrado(self, periodos: set[str], accion: str, detalle: str = '', parent=None) -> bool:
    periodos = {p for p in (periodos or set()) if p}
    if not periodos:
        return True
    lista = ', '.join(_res_v119ja_periodo_legible(p) for p in sorted(periodos))
    msg = (
        'El período está cerrado.\n\n'
        f'Período(s): {lista}\n'
        f'Acción: {accion}\n'
    )
    if detalle:
        msg += f'\nDetalle: {detalle}\n'
    if not _res_v119ja_es_admin(self):
        try:
            messagebox.showwarning('Cierre mensual / período cerrado', msg + '\nOperación bloqueada. Pedí a un Administrador que abra el período.', parent=parent or self)
        except Exception:
            pass
        _res_v119ja_log(self, 'BLOQUEADO_NO_ADMIN', f'{accion} | periodos={sorted(periodos)} | {detalle}')
        return False
    try:
        resp = askstring_modal(
            'Cierre mensual / período cerrado',
            msg + '\nUsuario Administrador: para guardar igual escribí exactamente MODIFICAR.\n\nSi cancelás o escribís otra cosa, no se modifica nada.',
            parent=parent or self,
            initialvalue=''
        )
    except Exception:
        resp = ''
    if str(resp or '').strip().upper() == 'MODIFICAR':
        try:
            setattr(self, '_v119ja_override_periodo_cerrado_once', True)
        except Exception:
            pass
        _res_v119ja_log(self, 'OVERRIDE_ADMIN', f'{accion} | periodos={sorted(periodos)} | {detalle}')
        return True
    _res_v119ja_log(self, 'CANCELADO_ADMIN', f'{accion} | periodos={sorted(periodos)} | {detalle}')
    return False


def _res_v119ja_periodos_item_y_resumen(self, item: dict | None = None, fecha_nueva: str = '', obj: dict | None = None) -> set[str]:
    closed = _res_v119ja_periodos_cerrados(self)
    if not closed:
        return set()
    out = set()
    item = item or {}
    for fecha in (item.get('fecha'), fecha_nueva):
        ym = _res_v119ja_normalizar_periodo(fecha)
        if ym in closed:
            out.add(ym)
    try:
        stmt_num = int((item or {}).get('stmt_num') or 0)
    except Exception:
        stmt_num = 0
    if stmt_num and isinstance(obj, dict):
        for st in list(obj.get('stmts') or []):
            try:
                if int((st or {}).get('num', 0) or 0) == stmt_num:
                    for k in ('fecha', 'fecha_emision', 'created_at', 'creado_at'):
                        ym = _res_v119ja_normalizar_periodo((st or {}).get(k))
                        if ym in closed:
                            out.add(ym)
                    break
            except Exception:
                continue
    return out
# ====================== FIN PRO_16 FIX V119JA RESUMENES BLOQUEO PERIODO ESTRICTO ======================

def _res_get_selected_item(self):
    self.res_sel_norm = _ctacte_key(getattr(self, 'res_sel_norm', '') or self._res_get_selected_key())
    if not self.res_sel_norm:
        return None
    tree = getattr(self, 'res_tree', None)
    if tree is None:
        return None
    sel = list(tree.selection())
    if not sel:
        return None
    try:
        target_id = int(str(sel[0]))
    except Exception:
        return None
    obj = self._res_get_obj(self.res_sel_norm)
    for it in list(obj.get('items', []) or []):
        try:
            if int((it or {}).get('id', 0) or 0) == target_id:
                return it
        except Exception:
            continue
    return None


def _res_editar_item(self):
    self.res_sel_norm = _ctacte_key(getattr(self, 'res_sel_norm', '') or self._res_get_selected_key())
    if not self.res_sel_norm:
        messagebox.showwarning('Resúmenes', 'Seleccioná un cliente.')
        return
    item = _res_get_selected_item(self)
    if not item:
        messagebox.showinfo('Resúmenes', 'Seleccioná un ítem.')
        return

    dlg = tk.Toplevel(self)
    dlg.title('Modificar ítem del resumen')
    dlg.transient(self)
    dlg.grab_set()
    dlg.resizable(False, False)

    orden_var = tk.StringVar(value=str(item.get('orden', '') or ''))
    factura_var = tk.StringVar(value=str(item.get('factura', '') or ''))
    fecha_var = tk.StringVar(value=str(item.get('fecha', '') or ''))
    monto_var = tk.StringVar(value=str(item.get('monto', '') or ''))
    iva_var = tk.StringVar(value=str(item.get('iva_pct', '') if item.get('iva_pct', None) is not None else ''))

    body = tk.Frame(dlg)
    body.pack(fill='both', expand=True, padx=12, pady=12)

    fields = [
        ('ORDEN/REMITO', orden_var),
        ('FACTURA', factura_var),
        ('FECHA', fecha_var),
        ('MONTO', monto_var),
    ]
    for row, (label, var) in enumerate(fields):
        tk.Label(body, text=label).grid(row=row, column=0, sticky='w', pady=4)
        ent = tk.Entry(body, textvariable=var, width=34)
        ent.grid(row=row, column=1, sticky='ew', padx=(8, 0), pady=4)
        if label == 'FECHA':
            ent.bind('<Double-1>', lambda e: self._open_date_picker(fecha_var))
            tk.Button(body, text='📅', command=lambda: self._open_date_picker(fecha_var)).grid(row=row, column=2, sticky='w', padx=(6,0), pady=4)
    tk.Label(body, text='IVA%').grid(row=4, column=0, sticky='w', pady=4)
    cb_iva = ttk.Combobox(body, textvariable=iva_var, values=['', '0', '10.5', '21', '27'], width=10, state='readonly')
    cb_iva.grid(row=4, column=1, sticky='w', padx=(8, 0), pady=4)
    body.grid_columnconfigure(1, weight=1)

    btns = tk.Frame(dlg)
    btns.pack(fill='x', padx=12, pady=(0, 12))

    def _save():
        orden = orden_var.get().strip()
        factura = factura_var.get().strip()
        fecha = fecha_var.get().strip()
        monto_txt = monto_var.get().strip()
        if not orden and not factura:
            messagebox.showwarning('Resúmenes', 'Completá ORDEN/REMITO o FACTURA.', parent=dlg)
            return
        if fecha and not parse_fecha_ddmmyyyy(fecha):
            messagebox.showwarning('Resúmenes', 'Fecha inválida.', parent=dlg)
            return
        try:
            monto = safe_float(monto_txt)
            if monto <= 0:
                raise ValueError
        except Exception:
            messagebox.showwarning('Resúmenes', 'Monto inválido.', parent=dlg)
            return
        try:
            iva_pct = safe_float(iva_var.get() or self.res_iva_pct_var.get() or '0')
        except Exception:
            iva_pct = safe_float(self.res_iva_pct_var.get() or '0')
        try:
            stmt_num_original = int(item.get('stmt_num') or 0)
        except Exception:
            stmt_num_original = 0
        try:
            obj_actual_v119ja = self._res_get_obj(self.res_sel_norm)
        except Exception:
            obj_actual_v119ja = {}
        periodos_cerrados_v119ja = _res_v119ja_periodos_item_y_resumen(self, item, fecha, obj_actual_v119ja)
        if periodos_cerrados_v119ja and not _res_v119ja_autorizar_cambio_periodo_cerrado(
            self, periodos_cerrados_v119ja, 'modificación de ítem en Resúmenes de cuenta',
            detalle=str(item.get('orden') or item.get('factura') or item.get('id') or ''), parent=dlg
        ):
            return
        item['orden'] = orden
        item['factura'] = factura
        item['fecha'] = fecha
        item['monto'] = float(monto)
        item['iva_pct'] = float(iva_pct)
        if stmt_num_original:
            try:
                self._res_recalcular_resumenes_por_items_v119im(self.res_sel_norm)
            except Exception as exc:
                try:
                    log_event('RESUMENES', 'V119IM_RECALC_ITEM_ERROR', detalle=f'{type(exc).__name__}: {exc}')
                except Exception:
                    pass
        try:
            self._save_resumenes()
        finally:
            try:
                setattr(self, '_v119ja_override_periodo_cerrado_once', False)
            except Exception:
                pass
        if stmt_num_original:
            try:
                self._res_regenerar_pdfs_stmts_async_v119in(self.res_sel_norm, stmt_num_original)
            except Exception as exc:
                try:
                    log_event('RESUMENES', 'V119IN_AUTO_PDF_SCHEDULE_ERROR', detalle=f'{type(exc).__name__}: {exc}')
                except Exception:
                    pass
        self._res_refresh_all()
        try:
            self.res_tree.selection_set(str(int(item.get('id', 0) or 0)))
            self.res_tree.focus(str(int(item.get('id', 0) or 0)))
        except Exception:
            pass
        dlg.destroy()

    tk.Button(btns, text='Guardar cambios', command=_save).pack(side='left')
    tk.Button(btns, text='Cancelar', command=dlg.destroy).pack(side='left', padx=6)
    try:
        dlg.wait_visibility()
        dlg.focus_force()
    except Exception:
        pass


def _res_items_popup_menu(self, event):
    tree = getattr(self, 'res_tree', None)
    if tree is None:
        return
    try:
        iid = tree.identify_row(event.y)
    except Exception:
        iid = ''
    if iid:
        try:
            tree.selection_set(iid)
            tree.focus(iid)
        except Exception:
            pass
    else:
        return
    if not hasattr(self, '_res_items_menu') or self._res_items_menu is None:
        m = tk.Menu(self, tearoff=0)
        m.add_command(label='Modificar ítem...', command=self._res_editar_item)
        m.add_command(label='Eliminar ítem', command=self._res_eliminar_item)
        self._res_items_menu = m
    try:
        self._res_items_menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            self._res_items_menu.grab_release()
        except Exception:
            pass


def _res_ui_find_frame(self):
    nb = getattr(self, 'notebook', None)
    if nb is None:
        return None
    try:
        for tab_id in nb.tabs():
            try:
                if str(nb.tab(tab_id, 'text') or '').strip() == 'Resúmenes de cuenta':
                    return nb.nametowidget(tab_id)
            except Exception:
                continue
    except Exception:
        pass
    return None


def _res_ui_hide_legacy_buttons(self, root):
    legacy_texts = {
        'GUARDAR RESUMEN DE CUENTA',
        'IMPRIMIR RESUMEN',
        'Enviar',
        'GUARDAR SALDO PENDIENTE',
        'IMPRIMIR SALDO PENDIENTE',
        'Marcar PDF pagado',
        'Eliminar resumen',
        'Eliminar item',
    }
    stack = [root]
    while stack:
        widget = stack.pop()
        try:
            children = list(widget.winfo_children())
        except Exception:
            children = []
        stack.extend(children)
        if isinstance(widget, tk.Button):
            try:
                txt = str(widget.cget('text') or '').strip()
            except Exception:
                txt = ''
            if txt in legacy_texts:
                try:
                    if widget.winfo_manager() == 'grid':
                        widget.grid_remove()
                    else:
                        widget.pack_forget()
                except Exception:
                    pass


def _res_ui_build_toolbar(self):
    frame = _res_ui_find_frame(self)
    if frame is None:
        return
    _res_ui_hide_legacy_buttons(self, frame)
    old = getattr(self, '_res_toolbar_frame', None)
    if old is not None:
        try:
            old.destroy()
        except Exception:
            pass
    children = list(frame.winfo_children())
    top_anchor = children[1] if len(children) > 1 else None
    info_anchor = children[2] if len(children) > 2 else None

    bar = tk.Frame(frame)
    if top_anchor is not None:
        bar.pack(fill='x', padx=10, pady=(0, 6), after=top_anchor)
    elif info_anchor is not None:
        bar.pack(fill='x', padx=10, pady=(0, 6), before=info_anchor)
    else:
        bar.pack(fill='x', padx=10, pady=(0, 6))
    self._res_toolbar_frame = bar

    def add_menu(label, items):
        mb = tk.Menubutton(bar, text=label, relief='raised', padx=10, pady=6)
        mb.pack(side='left', padx=(0, 6))
        menu = tk.Menu(mb, tearoff=0)
        for item_label, cmd in items:
            if item_label == '-':
                menu.add_separator()
            else:
                menu.add_command(label=item_label, command=cmd)
        mb.configure(menu=menu)
        return mb

    add_menu('Resumen', [
        ('Guardar resumen de cuenta', lambda: self._res_generar_stmt(do_print=False)),
        ('Imprimir resumen', self._res_imprimir_seleccionado),
        ('Enviar PDF', self._res_enviar_pdf),
        ('-', None),
        ('Marcar PDF pagado', self._res_marcar_stmt_pagado),
        ('Eliminar resumen', self._res_eliminar_stmt),
        ('Refrescar resumen', self._res_refresh_all),
    ])
    add_menu('Saldo pendiente', [
        ('Guardar saldo pendiente', lambda: self._res_guardar_saldo_pendiente(do_print=False)),
        ('Imprimir saldo pendiente', lambda: self._res_guardar_saldo_pendiente(do_print=True)),
    ])
    add_menu('Ítems', [
        ('Agregar ítem', self._res_agregar_item),
        ('Modificar ítem seleccionado', self._res_editar_item),
        ('Eliminar ítem seleccionado', self._res_eliminar_item),
    ])
    add_menu('Documentos', [
        ('Abrir PDF seleccionado', lambda: self._res_open_pdf_from_history(None)),
        ('Imprimir PDF', self._res_imprimir_seleccionado),
        ('Enviar PDF', self._res_enviar_pdf),
        ('Mostrar en carpeta', self._res_mostrar_pdf_en_carpeta),
    ])
    add_menu('Cliente / Vista', [
        ('Mostrar todos los clientes', self._res_refrescar_combo_clientes),
        ('Limpiar búsqueda', self._res_limpiar_busqueda),
        ('Recargar cliente actual', self._res_on_select_cliente),
    ])


def _res_ui_bind_context(self):
    tree = getattr(self, 'res_tree', None)
    if tree is not None:
        try:
            tree.bind('<Button-3>', self._res_items_popup_menu, add='+')
            tree.bind('<Double-1>', lambda e: self._res_editar_item(), add='+')
        except Exception:
            pass


def _res_ui_customize(self):
    _res_ui_build_toolbar(self)
    _res_ui_bind_context(self)


def _wrap_crear_tab_resumenes(original):
    def _wrapped(self, *args, **kwargs):
        result = original(self, *args, **kwargs)
        try:
            self._res_ui_customize()
        except Exception:
            pass
        return result
    try:
        _wrapped.__name__ = getattr(original, '__name__', '_crear_tab_resumenes')
    except Exception:
        pass
    return _wrapped


def bind_ctacte_methods(cls):
    cls._res_get_obj = _res_get_obj
    cls._res_get_selected_item = _res_get_selected_item
    cls._res_recalcular_resumenes_por_items_v119im = _res_recalcular_resumenes_por_items_v119im
    cls._res_regenerar_pdfs_stmts_async_v119in = _res_regenerar_pdfs_stmts_async_v119in
    cls._res_editar_item = _res_editar_item
    cls._res_items_popup_menu = _res_items_popup_menu
    cls._res_ui_find_frame = _res_ui_find_frame
    cls._res_ui_hide_legacy_buttons = _res_ui_hide_legacy_buttons
    cls._res_ui_build_toolbar = _res_ui_build_toolbar
    cls._res_ui_bind_context = _res_ui_bind_context
    cls._res_ui_customize = _res_ui_customize
    cls._rec_list = _rec_list
    cls._calc_resumen = _calc_resumen
    cls._res_refrescar_combo_clientes = _res_refrescar_combo_clientes
    cls._res_filtrar_combo_clientes = _res_filtrar_combo_clientes
    cls._res_limpiar_busqueda = _res_limpiar_busqueda
    cls._res_get_selected_key = _res_get_selected_key
    cls._res_on_select_cliente = _res_on_select_cliente
    cls._res_on_change_iva = _res_on_change_iva
    cls._res_toggle_sort_fecha = _res_toggle_sort_fecha
    cls._res_cargar_items = _res_cargar_items
    cls._res_cargar_pdfs = _res_cargar_pdfs
    cls._res_guardar_saldo_pendiente = _res_guardar_saldo_pendiente
    cls._res_imprimir_seleccionado = _res_imprimir_seleccionado
    cls._res_enviar_pdf = _res_enviar_pdf
    cls._res_mostrar_pdf_en_carpeta = _res_mostrar_pdf_en_carpeta
    cls._res_pdfs_popup_menu = _res_pdfs_popup_menu
    cls._res_open_pdf_from_history = _res_open_pdf_from_history
    cls._res_refresh_totals = _res_refresh_totals
    cls._res_refresh_all = _res_refresh_all
    cls._res_agregar_item = _res_agregar_item
    cls._res_eliminar_item = _res_eliminar_item
    cls._res_generar_stmt = _res_generar_stmt
    cls._res_marcar_stmt_pagado = _res_marcar_stmt_pagado
    cls._res_actualizar_stmts_pagados = _res_actualizar_stmts_pagados
    cls._rec_refrescar_combo_clientes = _rec_refrescar_combo_clientes
    cls._rec_get_selected_key = _rec_get_selected_key
    cls._rec_hist_refrescar_lista_clientes = _rec_hist_refrescar_lista_clientes
    cls._rec_refrescar_visual_multi_pc = _rec_refrescar_visual_multi_pc
    cls._rec_filtrar_combo_clientes = _rec_filtrar_combo_clientes
    cls._rec_limpiar_busqueda = _rec_limpiar_busqueda
    cls._rec_docs_eliminar_seleccionados = _rec_docs_eliminar_seleccionados
    cls._rec_docs_desvincular_por_recibo = _rec_docs_desvincular_por_recibo
    cls._rec_docs_marcar_vinculados = _rec_docs_marcar_vinculados
    cls._rec_docs_get_seleccionados = _rec_docs_get_seleccionados
    cls._rec_docs_refrescar = _rec_docs_refrescar
    cls._rec_on_select_cliente = _rec_on_select_cliente
    cls._rec_refrescar_campos_cheque = _rec_refrescar_campos_cheque
    cls._rec_limpiar_datos_cheque = _rec_limpiar_datos_cheque
    cls._rec_refrescar_pagos_actuales = _rec_refrescar_pagos_actuales
    cls._rec_agregar_pago = _rec_agregar_pago
    cls._rec_eliminar_pago_actual = _rec_eliminar_pago_actual
    cls._rec_cargar_historial = _rec_cargar_historial
    cls._rec_imprimir_seleccionado = _rec_imprimir_seleccionado
    cls._rec_open_pdf_doubleclick = _rec_open_pdf_doubleclick
    cls._rec_hist_popup_menu = _rec_hist_popup_menu
    cls._rec__eliminar_recibo_obj = _rec__eliminar_recibo_obj
    cls._rec_guardar_y_pdf = _rec_guardar_y_pdf
    cls._rec_eliminar_recibo = _rec_eliminar_recibo
    cls._rec_editar_recibo = _rec_editar_recibo
    cls._rec_reimprimir_pdf = _rec_reimprimir_pdf
    cls._res_eliminar_stmt = _res_eliminar_stmt
    cls._rec_enviar_pdf = _rec_enviar_pdf
    cls._rec_mostrar_pdf_en_carpeta = _rec_mostrar_pdf_en_carpeta
    try:
        if not bool(getattr(cls, '_res_ui_toolbar_wrapped', False)) and callable(getattr(cls, '_crear_tab_resumenes', None)):
            cls._crear_tab_resumenes = _wrap_crear_tab_resumenes(cls._crear_tab_resumenes)
            cls._res_ui_toolbar_wrapped = True
    except Exception:
        pass
