# -*- coding: utf-8 -*-
"""Panel de recepción/revisión de documentos creados desde la app móvil.

V03 app móvil/tablet:
- Muestra órdenes de servicio y remitos sincronizados desde Android.
- Permite ver detalle, marcar como revisado o volver a pendiente.
- Permite marcar PDF pendiente para regeneración posterior.
- Lee opcionalmente mobile_sync_inbox para trazabilidad técnica.

Diseñado para no romper el arranque: si PostgreSQL o alguna tabla no está
accesible, el panel muestra el error y el resto del programa sigue funcionando.
"""
from __future__ import annotations

import base64
import copy
import json
import os
import re
import subprocess
import time
import hashlib
import tempfile
import calendar
from datetime import datetime, date, timedelta
from typing import Any

import tkinter as tk
from tkinter import messagebox, simpledialog
from tkinter.scrolledtext import ScrolledText
from tkinter import ttk

try:
    from gv_core_logs import log_exception
except Exception:  # pragma: no cover
    def log_exception(*args, **kwargs):
        return None


_MOBILE_PANEL_VERSION = "V65_CONSTANCIAS_MOVIL_COMPARTIDAS"

# Carpeta separada para PDFs firmados originales sincronizados desde la app móvil.
# No se usa ORDENES DE SERVICIO para no pisar el PDF valorizado normal de PC.
MOBILE_OS_CONSTANCIA_FOLDER = "CONSTANCIAS ORDENES DE SERVICIO APP MOVIL"


def _txt(value: Any) -> str:
    return str(value if value is not None else "").strip()


def _money(value: Any) -> str:
    try:
        return f"{float(value or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "0,00"


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _is_mobile_record(record: dict[str, Any]) -> bool:
    if not isinstance(record, dict):
        return False
    if bool(record.get("origen_mobile")):
        return True
    if _txt(record.get("mobile_device_id")) or _txt(record.get("mobile_entity_id")):
        return True
    if _txt(record.get("uid")).startswith("mobile:"):
        return True
    if _txt(record.get("usuario")) == "app_movil" or _txt(record.get("updated_by")) == "app_movil":
        return True
    return False


def _rev_state(record: dict[str, Any]) -> str:
    val = _txt(record.get("mobile_revision_estado") or record.get("mobile_estado_revision") or record.get("revision_mobile_estado"))
    return val or "pendiente"


def _record_total(record: dict[str, Any]) -> float:
    for key in ("total", "importe_total", "total_final"):
        try:
            if record.get(key) not in (None, ""):
                return float(record.get(key) or 0)
        except Exception:
            pass
    return 0.0


def _record_cliente(record: dict[str, Any], tipo: str) -> str:
    if tipo == "remito":
        return _txt(record.get("cliente_nombre") or record.get("cliente") or record.get("nombre_cliente"))
    return _txt(record.get("cliente") or record.get("cliente_nombre") or record.get("nombre_cliente"))


def _record_fecha(record: dict[str, Any]) -> str:
    return _txt(record.get("fecha") or record.get("fecha_apertura") or record.get("created_at") or record.get("creado_at"))


def _record_numero(record: dict[str, Any]) -> str:
    return _txt(record.get("numero") or record.get("num") or record.get("mobile_numero_local") or record.get("id"))




def _mobile_parse_fecha_value(value: Any) -> date | None:
    """Convierte las fechas móviles/PC más comunes a date para filtros."""
    raw = _txt(value)
    if not raw:
        return None
    cleaned = raw.strip()
    # ISO de la app móvil: 2026-06-09T18:31:51.123 o con Z.
    try:
        iso = cleaned.replace("Z", "+00:00")
        return datetime.fromisoformat(iso).date()
    except Exception:
        pass
    # Fechas con texto agregado: usar la primera parte probable.
    candidates = [cleaned]
    if " " in cleaned:
        candidates.append(cleaned.split(" ", 1)[0])
    if "T" in cleaned:
        candidates.append(cleaned.split("T", 1)[0])
    fmts = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%Y/%m/%d")
    for cand in candidates:
        cand = cand.strip()
        for fmt in fmts:
            try:
                return datetime.strptime(cand, fmt).date()
            except Exception:
                pass
    # Último recurso: detectar dd/mm/yyyy o yyyy-mm-dd dentro del texto.
    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", cleaned)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        try:
            return date(y, mo, d)
        except Exception:
            pass
    m = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", cleaned)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception:
            pass
    return None


def _mobile_parse_fecha_entry(value: str) -> date | None:
    raw = _txt(value)
    if not raw:
        return None
    parsed = _mobile_parse_fecha_value(raw)
    if parsed:
        return parsed
    raise ValueError(f"Fecha inválida: {raw}. Usá dd/mm/aaaa.")


def _mobile_format_fecha_entry(value: date | datetime | None) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        value = value.date()
    return f"{value.day:02d}/{value.month:02d}/{value.year:04d}"


def _mobile_record_date(rec: dict[str, Any]) -> date | None:
    for key in ("fecha", "fecha_apertura", "created_at", "creado_at", "updated_at", "actualizado_at"):
        parsed = _mobile_parse_fecha_value(rec.get(key))
        if parsed:
            return parsed
    return None


def _mobile_panel_date_filter_apply(self, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    try:
        desde = _mobile_parse_fecha_entry(getattr(self, "mobile_fecha_desde_var").get()) if _txt(getattr(self, "mobile_fecha_desde_var").get()) else None
        hasta = _mobile_parse_fecha_entry(getattr(self, "mobile_fecha_hasta_var").get()) if _txt(getattr(self, "mobile_fecha_hasta_var").get()) else None
    except Exception as exc:
        try:
            self.mobile_status_var.set(str(exc))
        except Exception:
            pass
        return []
    if desde and hasta and hasta < desde:
        try:
            self.mobile_status_var.set("Filtro de fecha inválido: Hasta no puede ser menor que Desde.")
        except Exception:
            pass
        return []
    if not desde and not hasta:
        return rows
    out: list[dict[str, Any]] = []
    for item in rows:
        rec = item.get("record") or {}
        f = _mobile_record_date(rec)
        if f is None:
            continue
        if desde and f < desde:
            continue
        if hasta and f > hasta:
            continue
        out.append(item)
    return out


def _mobile_panel_date_filter_label(self) -> str:
    try:
        desde = _txt(self.mobile_fecha_desde_var.get())
        hasta = _txt(self.mobile_fecha_hasta_var.get())
    except Exception:
        return ""
    if desde and hasta:
        return f" | fechas: {desde} a {hasta}"
    if desde:
        return f" | desde: {desde}"
    if hasta:
        return f" | hasta: {hasta}"
    return ""


def _mobile_panel_clear_date_filter(self) -> None:
    try:
        self.mobile_fecha_desde_var.set("")
        self.mobile_fecha_hasta_var.set("")
    except Exception:
        pass
    _mobile_panel_refresh(self)


def _mobile_show_calendar_popup(self, target_var: tk.StringVar, title: str = "Seleccionar fecha") -> None:
    """Calendario simple sin dependencias externas (tkcalendar no viene instalado)."""
    try:
        current = _mobile_parse_fecha_value(target_var.get()) or date.today()
    except Exception:
        current = date.today()
    top = tk.Toplevel(self)
    top.title(title)
    top.transient(self)
    top.resizable(False, False)
    try:
        top.grab_set()
    except Exception:
        pass

    state = {"year": current.year, "month": current.month}
    body = ttk.Frame(top, padding=10)
    body.pack(fill="both", expand=True)
    header = ttk.Frame(body)
    header.pack(fill="x")
    lbl = ttk.Label(header, text="", width=22, anchor="center")
    lbl.pack(side="left", expand=True, fill="x", padx=4)

    grid = ttk.Frame(body)
    grid.pack(pady=(8, 0))

    def choose(day: int) -> None:
        try:
            target_var.set(_mobile_format_fecha_entry(date(state["year"], state["month"], day)))
        finally:
            try:
                top.destroy()
            except Exception:
                pass
        _mobile_panel_refresh(self)

    def render() -> None:
        for child in grid.winfo_children():
            child.destroy()
        # V_FIX_CALENDARIO_NOMBRE_MES: se arma el nombre en español a mano
        # (no con calendar.month_name) para no depender del idioma configurado
        # en Windows, y se muestra junto con el número de mes.
        meses_es = [
            "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
            "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
        ]
        month_name = meses_es[state["month"] - 1]
        lbl.configure(text=f"{state['month']:02d} - {month_name} {state['year']}")
        for col, name in enumerate(("Lu", "Ma", "Mi", "Ju", "Vi", "Sa", "Do")):
            ttk.Label(grid, text=name, width=4, anchor="center").grid(row=0, column=col, padx=1, pady=1)
        weeks = calendar.monthcalendar(state["year"], state["month"])
        for r, week in enumerate(weeks, start=1):
            for c, day in enumerate(week):
                if day == 0:
                    ttk.Label(grid, text="", width=4).grid(row=r, column=c, padx=1, pady=1)
                else:
                    ttk.Button(grid, text=str(day), width=4, command=lambda d=day: choose(d)).grid(row=r, column=c, padx=1, pady=1)

    def move(delta: int) -> None:
        m = state["month"] + delta
        y = state["year"]
        while m < 1:
            m += 12
            y -= 1
        while m > 12:
            m -= 12
            y += 1
        state["year"] = y
        state["month"] = m
        render()

    ttk.Button(header, text="<", width=3, command=lambda: move(-1)).pack(side="left")
    ttk.Button(header, text=">", width=3, command=lambda: move(1)).pack(side="right")
    footer = ttk.Frame(body)
    footer.pack(fill="x", pady=(8, 0))
    ttk.Button(footer, text="Hoy", command=lambda: choose(date.today().day) if state["year"] == date.today().year and state["month"] == date.today().month else (state.update({"year": date.today().year, "month": date.today().month}), render())).pack(side="left")
    ttk.Button(footer, text="Limpiar", command=lambda: (target_var.set(""), top.destroy(), _mobile_panel_refresh(self))).pack(side="left", padx=6)
    ttk.Button(footer, text="Cerrar", command=top.destroy).pack(side="right")
    render()
    try:
        top.update_idletasks()
        x = self.winfo_rootx() + 120
        y = self.winfo_rooty() + 120
        top.geometry(f"+{x}+{y}")
    except Exception:
        pass


def _record_target_id(record: dict[str, Any], tipo: str, index: int) -> str:
    if tipo == "orden":
        return _txt(record.get("uid") or record.get("id") or record.get("mobile_entity_id") or f"idx:{index}")
    return _txt(record.get("id") or record.get("uid") or record.get("mobile_entity_id") or f"idx:{index}")


def _record_items(record: dict[str, Any], tipo: str) -> list[dict[str, Any]]:
    if tipo == "orden":
        rows = record.get("repuestos")
        if isinstance(rows, list):
            return [x for x in rows if isinstance(x, dict)]
        rows = record.get("items")
        if isinstance(rows, list):
            return [x for x in rows if isinstance(x, dict)]
    rows = record.get("items")
    if isinstance(rows, list):
        return [x for x in rows if isinstance(x, dict)]
    return []


def _actor(self) -> str:
    try:
        user = getattr(self, "usuario_actual", None) or {}
        return _txt(user.get("usuario") or user.get("nombre") or "admin") or "admin"
    except Exception:
        return "admin"


def _mobile_load_runtime(self, names: tuple[str, ...] | list[str] | None = None) -> None:
    """Carga datos frescos desde PostgreSQL/repositorio sin depender de cerrar y abrir.

    V58: permite cargar solo las colecciones necesarias para el panel visible.
    Antes cada auto-refresco leía órdenes + remitos aunque la pestaña muestra
    únicamente órdenes; eso hacía más lenta toda la aplicación cuando la app
    móvil estaba integrada.
    """
    defaults = {
        "ordenes_servicio": {"_meta": {"next_num": 1, "version": 1}, "items": []},
        "remitos": {"_meta": {"next_id": 1, "next_num": 1}, "items": []},
    }
    wanted = tuple(names or ("ordenes_servicio", "remitos"))

    def _load_fresh_collection(name: str):
        default = defaults[name]
        backend = getattr(self, "data_backend", None)
        if backend is not None:
            try:
                backend.ensure_runtime()
            except Exception:
                pass
            try:
                if hasattr(backend, "load_collection_fresh"):
                    return backend.load_collection_fresh(name, default, share_cached=False)
            except TypeError:
                try:
                    return backend.load_collection_fresh(name, default)
                except Exception:
                    pass
            except Exception as exc:
                log_exception("APP_MOVIL", f"MOBILE_PANEL_LOAD_FRESH_{name}", exc)
        loader = getattr(self, f"_repo_load_{name}", None)
        if callable(loader):
            return loader()
        generic = getattr(self, "_repo_load_collection", None)
        if callable(generic):
            return generic(name, default)
        return getattr(self, name, default)

    for name in wanted:
        if name not in defaults:
            continue
        try:
            setattr(self, name, _load_fresh_collection(name))
        except Exception as exc:
            log_exception("APP_MOVIL", f"MOBILE_PANEL_LOAD_{name}", exc)


def _mobile_refresh_related_views(self) -> None:
    """Refresca vistas existentes luego de detectar entrada móvil nueva.

    V58: queda limitado por tiempo para evitar que el auto-refresco móvil
    dispare historiales pesados varias veces seguidas y trabe la UI general.
    """
    try:
        now_ts = time.time()
        last_ts = float(getattr(self, "_mobile_related_views_last_refresh_ts", 0.0) or 0.0)
        if now_ts - last_ts < 20.0:
            return
        setattr(self, "_mobile_related_views_last_refresh_ts", now_ts)
    except Exception:
        pass
    for fn_name in ("_os_hist_refresh", "_rem_hist_refrescar", "_rem_refrescar_lista_hist_clientes"):
        fn = getattr(self, fn_name, None)
        if callable(fn):
            try:
                fn()
            except Exception as exc:
                log_exception("APP_MOVIL", f"MOBILE_REFRESH_VIEW_{fn_name}", exc)


def _mobile_cliente_nombre_for_item(item: dict[str, Any]) -> str:
    rec = item.get("record") or {}
    return _record_cliente(rec, "remito" if item.get("tipo") == "remito" else "orden") or "SIN CLIENTE"


def _mobile_clientes_actuales(self) -> list[dict[str, Any]] | None:
    try:
        clientes = _mobile_load_collection(self, "clientes", [])
        return clientes if isinstance(clientes, list) else []
    except Exception:
        try:
            clientes = getattr(self, "clientes", None)
            if isinstance(clientes, list):
                return clientes
        except Exception:
            pass
    return None


def _mobile_cliente_exists_for_record(self, rec: dict[str, Any], tipo: str) -> bool:
    """True si el cliente de una orden móvil sigue existiendo en Clientes.

    V28: al eliminar un cliente, sus órdenes móviles recibidas no deben seguir
    apareciendo en "Recibidas desde app". Se busca por id/_uid/cliente_key/CUIT
    y, como último recurso, por nombre exacto normalizado. Si no se puede cargar
    Clientes, no se borra nada para evitar pérdida accidental por un error de IO.
    """
    clientes = _mobile_clientes_actuales(self)
    if clientes is None:
        return True
    if not clientes:
        return False
    nombre = _txt(rec.get("cliente") or rec.get("cliente_nombre") or rec.get("nombre_cliente")).lower()
    mobile_key = _txt(rec.get("cliente_key") or rec.get("cliente_id") or rec.get("mobile_cliente_id"))
    mobile_digits = re.sub(r"\D+", "", _txt(mobile_key or rec.get("cliente_cuit") or rec.get("cuit")))
    for idx, c in enumerate(clientes):
        if not isinstance(c, dict):
            continue
        nm = _txt(c.get("nombre") or c.get("razon_social") or c.get("cliente_nombre")).lower()
        cuit_digits = re.sub(r"\D+", "", _txt(c.get("cuit")))
        variants = {
            _txt(c.get("id")),
            _txt(c.get("_uid")),
            _txt(c.get("uid")),
            _txt(c.get("cliente_key")),
            cuit_digits,
            f"cuit:{cuit_digits}" if cuit_digits else "",
            f"idx:{idx}:{_txt(c.get('nombre') or c.get('razon_social'))}" if _txt(c.get("nombre") or c.get("razon_social")) else "",
        }
        if mobile_key and mobile_key in variants:
            return True
        if mobile_digits and cuit_digits and mobile_digits == cuit_digits:
            return True
        if nombre and nm and nombre == nm:
            return True
    return False


def _mobile_purge_deleted_client_docs(self, collections: tuple[str, ...] | list[str] | None = None) -> int:
    """Elimina de ordenes_servicio/remitos móviles vinculados a clientes borrados.

    V58: cachea Clientes una sola vez y permite purgar solo la colección visible.
    """
    removed = 0
    wanted = set(collections or ("ordenes_servicio", "remitos"))
    try:
        clientes_cache = _mobile_clientes_actuales(self)
    except Exception:
        clientes_cache = None

    def _exists_with_cache(rec: dict[str, Any], tipo: str) -> bool:
        if clientes_cache is None:
            return True
        if not clientes_cache:
            return False
        nombre = _txt(rec.get("cliente") or rec.get("cliente_nombre") or rec.get("nombre_cliente")).lower()
        mobile_key = _txt(rec.get("cliente_key") or rec.get("cliente_id") or rec.get("mobile_cliente_id"))
        mobile_digits = re.sub(r"\D+", "", _txt(mobile_key or rec.get("cliente_cuit") or rec.get("cuit")))
        for idx, c in enumerate(clientes_cache):
            if not isinstance(c, dict):
                continue
            nm = _txt(c.get("nombre") or c.get("razon_social") or c.get("cliente_nombre")).lower()
            cuit_digits = re.sub(r"\D+", "", _txt(c.get("cuit")))
            variants = {
                _txt(c.get("id")), _txt(c.get("_uid")), _txt(c.get("uid")), _txt(c.get("cliente_key")),
                cuit_digits, f"cuit:{cuit_digits}" if cuit_digits else "",
                f"idx:{idx}:{_txt(c.get('nombre') or c.get('razon_social'))}" if _txt(c.get("nombre") or c.get("razon_social")) else "",
            }
            if mobile_key and mobile_key in variants:
                return True
            if mobile_digits and cuit_digits and mobile_digits == cuit_digits:
                return True
            if nombre and nm and nombre == nm:
                return True
        return False

    for collection, tipo in (("ordenes_servicio", "orden"), ("remitos", "remito")):
        if collection not in wanted:
            continue
        try:
            loader = getattr(self, "_repo_load_ordenes_servicio", None) if collection == "ordenes_servicio" else getattr(self, "_repo_load_remitos", None)
            data = loader() if callable(loader) else getattr(self, collection, {"items": []})
            if not isinstance(data, dict):
                continue
            items = data.get("items")
            if not isinstance(items, list):
                continue
            kept = []
            changed = False
            for rec in items:
                if isinstance(rec, dict) and _is_mobile_record(rec) and not _exists_with_cache(rec, tipo):
                    removed += 1
                    changed = True
                    continue
                kept.append(rec)
            if changed:
                data["items"] = kept
                _save_repo_collection(self, collection, data)
        except Exception as exc:
            log_exception("APP_MOVIL", f"MOBILE_PURGE_DELETED_CLIENTS_{collection}", exc)
    return removed


def _collect_mobile_docs(self) -> list[dict[str, Any]]:
    filtro_tipo = _txt(getattr(self, "_mobile_panel_filter_tipo", "")).lower()
    if filtro_tipo == "orden":
        collections = ("ordenes_servicio",)
    elif filtro_tipo == "remito":
        collections = ("remitos",)
    else:
        collections = ("ordenes_servicio", "remitos")
    _mobile_load_runtime(self, collections)
    try:
        # No purgar en cada tick: era una de las causas de lentitud, porque
        # cargaba Clientes y revisaba todos los documentos móviles cada 3 s.
        now_ts = time.time()
        last_purge = float(getattr(self, "_mobile_deleted_clients_last_purge_ts", 0.0) or 0.0)
        if now_ts - last_purge > 300.0:
            setattr(self, "_mobile_deleted_clients_last_purge_ts", now_ts)
            removed = _mobile_purge_deleted_client_docs(self, collections)
            if removed:
                _mobile_load_runtime(self, collections)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PURGE_DELETED_CLIENTS", exc)
    out: list[dict[str, Any]] = []

    if "ordenes_servicio" in collections:
        ordenes = getattr(self, "ordenes_servicio", None)
        rows_os = ordenes.get("items", []) if isinstance(ordenes, dict) else []
        if isinstance(rows_os, list):
            for idx, rec in enumerate(rows_os):
                if isinstance(rec, dict) and _is_mobile_record(rec):
                    out.append({
                        "tipo": "orden",
                        "coleccion": "ordenes_servicio",
                        "index": idx,
                        "target_id": _record_target_id(rec, "orden", idx),
                        "record": rec,
                    })

    if "remitos" in collections:
        remitos = getattr(self, "remitos", None)
        rows_rem = remitos.get("items", []) if isinstance(remitos, dict) else []
        if isinstance(rows_rem, list):
            for idx, rec in enumerate(rows_rem):
                if isinstance(rec, dict) and _is_mobile_record(rec):
                    out.append({
                        "tipo": "remito",
                        "coleccion": "remitos",
                        "index": idx,
                        "target_id": _record_target_id(rec, "remito", idx),
                        "record": rec,
                    })

    def _sort_key(item: dict[str, Any]):
        rec = item.get("record") or {}
        return _txt(rec.get("updated_at") or rec.get("actualizado_at") or rec.get("created_at") or rec.get("creado_at") or _record_fecha(rec))

    return sorted(out, key=_sort_key, reverse=True)

def _find_repo_record(self, collection: str, target_id: str, fallback_index: int | None = None) -> tuple[dict[str, Any], list[dict[str, Any]], int, dict[str, Any]]:
    if collection == "ordenes_servicio":
        loader = getattr(self, "_repo_load_ordenes_servicio", None)
        data = loader() if callable(loader) else getattr(self, "ordenes_servicio", {"items": []})
        if not isinstance(data, dict):
            data = {"_meta": {"next_num": 1}, "items": []}
        items = data.setdefault("items", [])
        keys = ("uid", "id", "mobile_entity_id")
    else:
        loader = getattr(self, "_repo_load_remitos", None)
        data = loader() if callable(loader) else getattr(self, "remitos", {"items": []})
        if not isinstance(data, dict):
            data = {"_meta": {"next_id": 1, "next_num": 1}, "items": []}
        items = data.setdefault("items", [])
        keys = ("id", "uid", "mobile_entity_id")

    if not isinstance(items, list):
        items = []
        data["items"] = items

    target = _txt(target_id)
    for idx, rec in enumerate(items):
        if not isinstance(rec, dict):
            continue
        for key in keys:
            if _txt(rec.get(key)) == target:
                return data, items, idx, rec
    if fallback_index is not None:
        try:
            idx = int(fallback_index)
            rec = items[idx]
            if isinstance(rec, dict):
                return data, items, idx, rec
        except Exception:
            pass
    raise KeyError(f"No se encontró el documento móvil {collection}/{target_id}")


def _save_repo_collection(self, collection: str, data: dict[str, Any]) -> None:
    if collection == "ordenes_servicio":
        setattr(self, "ordenes_servicio", data)
        saver = getattr(self, "_repo_save_ordenes_servicio", None)
    else:
        setattr(self, "remitos", data)
        saver = getattr(self, "_repo_save_remitos", None)
    if callable(saver):
        saver(data)
    else:
        generic = getattr(self, "_repo_save_collection", None)
        if callable(generic):
            generic(collection, data)


def _mobile_fetch_remote_marker(self) -> str:
    """Devuelve un marcador liviano de cambios móviles en PostgreSQL.

    Se consulta solo metadata: updated_at de ordenes/remitos y último registro de
    mobile_sync_inbox. Sirve para refrescar solo cuando realmente entró algo nuevo.
    """
    try:
        backend = getattr(self, "data_backend", None)
        if backend is None or str(getattr(backend, "mode", "") or "").lower() != "postgres":
            return "no-postgres"
        backend.ensure_runtime()
        repo = None
        try:
            repo = backend.repositories.get("clientes") or next(iter(backend.repositories.values()))
        except Exception:
            repo = None
        if repo is None or not hasattr(repo, "_connect"):
            return "no-repo"
        conn = repo._connect()
        try:
            cur = conn.cursor()
            try:
                try:
                    cur.execute(
                        """
                        SELECT collection_name, updated_at::text
                        FROM app_collections
                        WHERE collection_name IN ('ordenes_servicio','remitos')
                        ORDER BY collection_name
                        """
                    )
                    coll_rows = cur.fetchall() or []
                except Exception:
                    coll_rows = []
                try:
                    cur.execute(
                        """
                        SELECT coalesce(max(id),0)::text,
                               coalesce(max(processed_at),'epoch'::timestamptz)::text
                        FROM mobile_sync_inbox
                        """
                    )
                    inbox_row = cur.fetchone() or ("0", "")
                except Exception:
                    inbox_row = ("0", "")
            finally:
                try:
                    cur.close()
                except Exception:
                    pass
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return json.dumps({"collections": coll_rows, "inbox": inbox_row}, ensure_ascii=False, default=str)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_FETCH_REMOTE_MARKER", exc)
        return "error:" + type(exc).__name__


def _mobile_panel_is_visible(self) -> bool:
    try:
        nb = getattr(self, "os_nb", None)
        frame = getattr(self, "_tab_mobile", None)
        if nb is None or frame is None:
            return True
        return str(nb.select()) == str(frame)
    except Exception:
        return True


def _mobile_panel_poll_tick(self) -> None:
    """Auto-refresco real del panel móvil sin trabar toda la aplicación.

    V58: deja de reconstruir la tabla completa cada 3 segundos. Ahora consulta
    primero un marcador liviano de PostgreSQL y solo recarga cuando cambió algo
    o cada cierto tiempo de seguridad. Esto mantiene la sincronización automática
    pero baja muchísimo la carga sobre la UI y PostgreSQL.
    """
    next_ms = 8000
    try:
        tree = getattr(self, "mobile_docs_tree", None)
        if tree is not None:
            visible = _mobile_panel_is_visible(self)
            next_ms = 6000 if visible else 15000
            now_ts = time.time()
            marker = _mobile_fetch_remote_marker(self)
            last_marker = getattr(self, "_mobile_remote_marker_last", None)
            last_full = float(getattr(self, "_mobile_panel_last_refresh_ts", 0.0) or 0.0)
            marker_changed = bool(marker and marker != last_marker)
            # Fallback para instalaciones donde el marcador no cambia por caché
            # o por versiones anteriores: refresco completo espaciado, no cada tick.
            fallback_seconds = 45.0 if visible else 120.0
            due_by_time = (now_ts - last_full) > fallback_seconds
            if marker_changed or due_by_time:
                if marker:
                    setattr(self, "_mobile_remote_marker_last", marker)
                _mobile_panel_refresh(self, silent=True, force=False, refresh_inbox=False)
                if marker_changed:
                    _mobile_refresh_related_views(self)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PANEL_POLL_TICK", exc)
    finally:
        try:
            after_id = self.after(next_ms, lambda app=self: _mobile_panel_poll_tick(app))
            setattr(self, "_mobile_panel_poll_after_id", after_id)
        except Exception:
            pass


def _mobile_panel_start_polling(self) -> None:
    """Arranca/rearranca el auto-refresco real del panel móvil.

    V25: cancela cualquier tick viejo y programa uno nuevo. Esto evita que una
    PC cliente quede con el flag activo pero sin refresco programado.
    """
    try:
        old_after = getattr(self, "_mobile_panel_poll_after_id", None)
        if old_after:
            try:
                self.after_cancel(old_after)
            except Exception:
                pass
        setattr(self, "_mobile_panel_polling_started", True)
        setattr(self, "_mobile_panel_polling_last_start", _now())
        after_id = self.after(2500, lambda app=self: _mobile_panel_poll_tick(app))
        setattr(self, "_mobile_panel_poll_after_id", after_id)
    except Exception:
        pass




def _mobile_load_collection(self, name: str, default: Any) -> Any:
    """Carga una colección real y actualiza el atributo del app."""
    loader = getattr(self, f"_repo_load_{name}", None)
    data = None
    if callable(loader):
        data = loader()
    else:
        generic = getattr(self, "_repo_load_collection", None)
        if callable(generic):
            data = generic(name, default)
    if data is None:
        data = getattr(self, name, default)
    setattr(self, name, data)
    return data


def _mobile_save_many(self, payloads: dict[str, Any]) -> None:
    saver_many = getattr(self, "_repo_save_many", None)
    if callable(saver_many):
        saver_many(payloads)
        return
    for name, data in (payloads or {}).items():
        saver = getattr(self, f"_repo_save_{name}", None)
        if callable(saver):
            saver(data)
        else:
            generic = getattr(self, "_repo_save_collection", None)
            if callable(generic):
                generic(name, data)


def _mobile_safe_filename(value: str) -> str:
    text = re.sub(r"[^A-Za-z0-9_\-.]+", "_", _txt(value))[:90]
    return text or "documento"


def _mobile_pdf_output_dir(self, tipo: str = "", rec: dict[str, Any] | None = None) -> str:
    """Devuelve la carpeta donde guardar PDFs móviles.

    V08: usa primero la carpeta compartida central configurada en el programa,
    igual que los PDFs generados desde PC. Si no hay carpeta compartida activa,
    conserva un fallback local para no cortar la operación.
    """
    rec = rec or {}
    tipo_norm = _txt(tipo).lower()
    cliente = _record_cliente(rec, "remito" if tipo_norm == "remito" else "orden") or "SIN_CLIENTE"
    fecha = _record_fecha(rec) or _now()
    # Las constancias firmadas de órdenes hechas desde la app se guardan
    # separadas de las órdenes valorizadas normales de PC.
    tipo_carpeta = "REMITOS" if tipo_norm == "remito" else MOBILE_OS_CONSTANCIA_FOLDER
    subfolders = ["APP_MOVIL"] if tipo_norm == "remito" else []
    try:
        from gv_core_shared_files import build_shared_document_folder
        folder = build_shared_document_folder(
            self,
            kind="pdf",
            tipo=tipo_carpeta,
            entidad=cliente,
            fecha=fecha,
            usar_entidad=True,
            usar_fecha=True,
            subfolders=subfolders,
            create=True,
        )
        if folder:
            os.makedirs(folder, exist_ok=True)
            return folder
    except Exception as exc:
        try:
            log_exception("APP_MOVIL", "MOBILE_SHARED_PDF_FOLDER", exc)
        except Exception:
            pass

    for mod_name in ("gv_core_config", "gestorfacturaa_pro03_paso3d"):
        try:
            mod = __import__(mod_name)
            base = _txt(getattr(mod, "BASE_DIR", "")) or _txt(getattr(mod, "APP_DIR", ""))
            if base:
                path = os.path.join(base, tipo_carpeta, *(subfolders or []))
                os.makedirs(path, exist_ok=True)
                return path
        except Exception:
            pass
    path = os.path.join(os.getcwd(), tipo_carpeta, *(subfolders or []))
    os.makedirs(path, exist_ok=True)
    return path


def _mobile_register_generated_pdf(self, rec: dict[str, Any], tipo: str, path: str) -> None:
    """Registra el PDF en el índice de archivos compartidos para abrirlo desde otras PCs."""
    try:
        from gv_core_shared_files import register_generated_file
        tipo_norm = _txt(tipo).lower()
        register_generated_file(
            self,
            file_path=path,
            kind="pdf",
            tipo_documento="REMITO" if tipo_norm == "remito" else "COMPROBANTE ORDEN DE SERVICIO",
            tipo_carpeta="REMITOS" if tipo_norm == "remito" else MOBILE_OS_CONSTANCIA_FOLDER,
            coleccion_origen="remitos" if tipo_norm == "remito" else "ordenes_servicio",
            entidad=_record_cliente(rec, "remito" if tipo_norm == "remito" else "orden"),
            entidad_tipo="cliente",
            fecha_documento=_record_fecha(rec),
            numero_documento=_record_numero(rec),
            subfolders=["APP_MOVIL"] if tipo_norm == "remito" else [],
            metadata_extra={
                "origen_mobile": True,
                "mobile_device_id": rec.get("mobile_device_id", ""),
                "mobile_entity_id": rec.get("mobile_entity_id", ""),
                "firma": bool(_txt(rec.get("mobile_firma_base64") or rec.get("firma_base64"))),
                "sin_precios_visibles": True,
                "items": len(_record_items(rec, "orden" if tipo_norm == "orden" else "remito")),
            },
        )
    except Exception as exc:
        try:
            log_exception("APP_MOVIL", "MOBILE_REGISTER_PDF", exc)
        except Exception:
            pass

def _mobile_decode_signature(sig_b64: str) -> bytes | None:
    raw = _txt(sig_b64)
    if not raw:
        return None
    try:
        if raw.startswith("data:") and "," in raw:
            raw = raw.split(",", 1)[1]
        return base64.b64decode(raw, validate=False)
    except Exception:
        return None


def _mobile_signature_temp_file(sig_b64: str) -> str:
    data = _mobile_decode_signature(sig_b64)
    if not data:
        return ""
    try:
        fd, path = tempfile.mkstemp(prefix="firma_movil_", suffix=".png")
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
        return path
    except Exception:
        return ""


def _mobile_open_file(path: str) -> None:
    path = _txt(path)
    if not path or not os.path.exists(path):
        raise FileNotFoundError(path or "Archivo no encontrado")
    if os.name == "nt":
        os.startfile(path)  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", path])


def _mobile_resolve_existing_file(self, path: str, *, kind: str = "pdf") -> str:
    """Resuelve rutas generadas en servidor para abrirlas desde PC cliente."""
    original = _txt(path)
    if not original:
        return ""
    try:
        if os.path.isfile(original):
            return original
    except Exception:
        pass
    for mod_name, fn_name in (("gv_core_utils", "resolver_ruta_archivo_generado"),):
        try:
            mod = __import__(mod_name)
            fn = getattr(mod, fn_name, None)
            if callable(fn):
                resolved = _txt(fn(original, source=self, kind=kind, search=True))
                if resolved and os.path.isfile(resolved):
                    return resolved
        except Exception:
            pass
    try:
        from gv_core_shared_files import resolve_existing_generated_path
        resolved = _txt(resolve_existing_generated_path(self, original, kind=kind, search=True))
        if resolved and os.path.isfile(resolved):
            return resolved
    except Exception:
        pass
    return original


def _mobile_resolve_existing_folder(self, folder: str, rec: dict[str, Any] | None = None, tipo: str = "") -> str:
    """Resuelve carpetas de adjuntos móviles entre servidor/PC cliente."""
    original = _txt(folder)
    if original and os.path.isdir(original):
        return original

    rec = rec or {}
    # Primero intenta resolver por algún archivo adjunto individual.
    for adj in list(rec.get("adjuntos") or []):
        if not isinstance(adj, dict):
            continue
        for key in ("path", "ruta", "ruta_absoluta", "server_path"):
            raw = _txt(adj.get(key))
            if not raw:
                continue
            resolved = _mobile_resolve_existing_file(self, raw, kind="general")
            if resolved and os.path.isfile(resolved):
                return os.path.dirname(resolved)

    # Reconstruye la carpeta esperada sobre la carpeta compartida actual.
    try:
        from gv_core_shared_files import build_shared_document_folder
        tipo_norm = "remito" if _txt(tipo).lower() == "remito" else "orden"
        tipo_carpeta = "REMITOS" if tipo_norm == "remito" else "ORDENES DE SERVICIO"
        numero = _record_numero(rec) or _txt(rec.get("mobile_numero_original") or rec.get("mobile_entity_id"))
        cliente = _record_cliente(rec, "remito" if tipo_norm == "remito" else "orden") or "SIN_CLIENTE"
        fecha = _record_fecha(rec) or _now()
        candidates = []
        for kind in ("general", "pdf", ""):
            try:
                cand = build_shared_document_folder(
                    self,
                    kind=kind or "general",
                    tipo=tipo_carpeta,
                    entidad=cliente,
                    fecha=fecha,
                    usar_entidad=True,
                    usar_fecha=True,
                    subfolders=["APP_MOVIL", "ADJUNTOS", _mobile_safe_filename(numero)],
                    create=False,
                )
                if cand:
                    candidates.append(cand)
            except Exception:
                pass
        # Si cambió el número definitivo, intenta también el número móvil original.
        orig_num = _txt(rec.get("mobile_numero_original") or rec.get("mobile_numero_local"))
        if orig_num and orig_num != numero:
            for kind in ("general", "pdf", ""):
                try:
                    cand = build_shared_document_folder(
                        self, kind=kind or "general", tipo=tipo_carpeta, entidad=cliente, fecha=fecha,
                        usar_entidad=True, usar_fecha=True, subfolders=["APP_MOVIL", "ADJUNTOS", _mobile_safe_filename(orig_num)], create=False
                    )
                    if cand:
                        candidates.append(cand)
                except Exception:
                    pass
        for cand in candidates:
            try:
                if cand and os.path.isdir(cand):
                    return cand
            except Exception:
                pass
    except Exception:
        pass

    # Último recurso: busca una carpeta con el mismo nombre dentro de raíces compartidas.
    try:
        from gv_core_shared_files import shared_files_root_for
        base_names = [os.path.basename(original)] if original else []
        num = _mobile_safe_filename(_record_numero(rec) or _txt(rec.get("mobile_numero_original") or rec.get("mobile_entity_id")))
        if num:
            base_names.append(num)
        roots = []
        for kind in ("general", "pdf"):
            root = _txt(shared_files_root_for(self, kind=kind))
            if root and os.path.isdir(root):
                roots.append(root)
        for root in roots:
            for dirpath, dirnames, _filenames in os.walk(root):
                if os.path.basename(dirpath) in base_names:
                    return dirpath
    except Exception:
        pass

    return original


def _mobile_generate_pdf_valorizado_record(self, item: dict[str, Any], open_after: bool = False) -> str:
    """Genera un PDF paralelo valorizado, sin firma, sin tocar la constancia firmada."""
    collection = item.get("coleccion")
    data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
    tipo = "remito" if _txt(item.get("tipo")).lower() == "remito" else "orden"
    if not _mobile_record_valorizada(rec, tipo):
        raise RuntimeError("Primero tenés que valorizar el documento móvil.")
    try:
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.lib import colors
    except Exception as exc:
        raise RuntimeError(f"ReportLab no está disponible: {exc}")

    def esc(s: Any) -> str:
        return str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def fmt_qty(v: Any) -> str:
        try:
            n = float(v or 0)
            return str(int(n)) if abs(n - int(n)) < 0.00001 else f"{n:.2f}".replace(".", ",")
        except Exception:
            return _txt(v)

    out_dir = _mobile_pdf_output_dir(self, tipo, rec)
    numero = _record_numero(rec) or _txt(rec.get("mobile_entity_id")) or _now().replace(":", "")
    cliente = _record_cliente(rec, "remito" if tipo == "remito" else "orden")
    filename = f"{'OrdenServicio' if tipo == 'orden' else 'REMITO'}_APP_MOVIL_VALORIZADO_{_mobile_safe_filename(numero)}_{_mobile_safe_filename(cliente)}.pdf"
    path = os.path.join(out_dir, filename)

    totals = _mobile_recalcular_totales_record(rec, tipo)
    styles = getSampleStyleSheet()
    normal = ParagraphStyle("ValNormal", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=11)
    small = ParagraphStyle("ValSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10)
    bold = ParagraphStyle("ValBold", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10, leading=12)
    title = ParagraphStyle("ValTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=14, leading=17, alignment=1)

    story: list[Any] = []
    story.append(Paragraph("DOCUMENTO MÓVIL VALORIZADO", title))
    story.append(Paragraph("Uso interno / cuenta corriente / facturación. No reemplaza la constancia firmada original.", small))
    story.append(Spacer(1, 6))
    story.append(Table([
        [Paragraph("<b>Tipo</b>", small), Paragraph("Orden de servicio" if tipo == "orden" else "Remito", small), Paragraph("<b>Número</b>", small), Paragraph(esc(numero), small)],
        [Paragraph("<b>Fecha</b>", small), Paragraph(esc(_record_fecha(rec)), small), Paragraph("<b>Cliente</b>", small), Paragraph(esc(cliente), small)],
    ], colWidths=[28*mm, 56*mm, 28*mm, 70*mm], style=[
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("GRID", (0,0), (-1,-1), 0.25, colors.lightgrey),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("BACKGROUND", (0,0), (0,-1), colors.whitesmoke),
        ("BACKGROUND", (2,0), (2,-1), colors.whitesmoke),
    ]))
    story.append(Spacer(1, 8))

    rows = [[Paragraph("<b>Código</b>", small), Paragraph("<b>Descripción</b>", small), Paragraph("<b>Cant.</b>", small), Paragraph("<b>Precio</b>", small), Paragraph("<b>IVA</b>", small), Paragraph("<b>Total</b>", small)]]
    for r in _record_items(rec, "orden" if tipo == "orden" else "remito"):
        if not isinstance(r, dict):
            continue
        rows.append([
            Paragraph(esc(r.get("codigo", "")), small),
            Paragraph(esc(r.get("descripcion", "")), small),
            Paragraph(fmt_qty(r.get("cantidad", 0)), small),
            Paragraph("$ " + _money(_mobile_item_price(r)), small),
            Paragraph(_txt(_mobile_item_iva(r)).replace(".", ",") + "%", small),
            Paragraph("$ " + _money(r.get("total") or 0), small),
        ])
    if tipo == "orden" and (_mobile_float(rec.get("mano_obra_precio"), 0.0) > 0 or _txt(rec.get("detalle_mano_obra"))):
        rows.append(["", Paragraph("Servicio, mano de obra y viaje", small), Paragraph("1", small), Paragraph("$ " + _money(rec.get("mano_obra_precio")), small), Paragraph(_txt(rec.get("mano_obra_iva_pct") or 0).replace(".", ",") + "%", small), Paragraph("$ " + _money(rec.get("mano_obra_total") or 0), small)])
    if len(rows) == 1:
        rows.append(["", Paragraph("Sin ítems valorizados", small), "", "", "", ""])
    table = Table(rows, colWidths=[24*mm, 82*mm, 18*mm, 24*mm, 16*mm, 24*mm], repeatRows=1)
    table.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("GRID", (0,0), (-1,-1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0,0), (-1,0), colors.whitesmoke),
        ("ALIGN", (2,1), (-1,-1), "RIGHT"),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    story.append(Paragraph("<b>Detalle valorizado</b>", bold))
    story.append(table)
    story.append(Spacer(1, 8))
    story.append(Table([
        [Paragraph("<b>Neto</b>", small), Paragraph("$ " + _money(totals.get("neto")), small)],
        [Paragraph("<b>IVA</b>", small), Paragraph("$ " + _money(totals.get("iva")), small)],
        [Paragraph("<b>Total</b>", bold), Paragraph("$ " + _money(totals.get("total")), bold)],
    ], colWidths=[132*mm, 50*mm], style=[
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("GRID", (0,0), (-1,-1), 0.25, colors.lightgrey),
        ("ALIGN", (1,0), (1,-1), "RIGHT"),
        ("BACKGROUND", (0,2), (-1,2), colors.whitesmoke),
    ]))
    obs = _txt(rec.get("observaciones") or rec.get("detalle_mano_obra"))
    if obs:
        story.append(Spacer(1, 8))
        story.append(Paragraph("<b>Observaciones</b>", bold))
        story.append(Paragraph(esc(obs).replace("\n", "<br/>"), normal))

    SimpleDocTemplate(path, pagesize=A4, rightMargin=14*mm, leftMargin=14*mm, topMargin=14*mm, bottomMargin=14*mm).build(story)
    rec["pdf_valorizado_path"] = path
    rec["mobile_pdf_valorizado_generado_at"] = _now()
    rec["mobile_pdf_valorizado_generado_por"] = _actor(self)
    rec["updated_at"] = _now()
    rec["updated_by"] = _actor(self)
    _save_repo_collection(self, collection, data)
    try:
        _mobile_register_generated_pdf(self, rec, tipo, path)
    except Exception:
        pass
    if open_after:
        _mobile_open_file(path)
    return path


def _mobile_panel_generate_pdf_valorizado(self, open_after: bool = True) -> None:
    item = _selected_doc(self)
    if not item:
        return
    try:
        path = _mobile_generate_pdf_valorizado_record(self, item, open_after=open_after)
        messagebox.showinfo("App móvil", f"PDF valorizado generado correctamente:\n{path}")
        try:
            _mobile_panel_refresh(self, silent=True)
        except Exception:
            pass
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_GENERATE_PDF_VALORIZADO", exc)
        messagebox.showerror("App móvil", f"No se pudo generar el PDF valorizado:\n{exc}")


def _mobile_panel_open_pdf_valorizado(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    rec = item.get("record") or {}
    path = _txt(rec.get("pdf_valorizado_path"))
    try:
        path = _mobile_resolve_existing_file(self, path, kind="pdf")
        if not path or not os.path.exists(path):
            if messagebox.askyesno("App móvil", "Este documento no tiene PDF valorizado o no se encontró.\n¿Generarlo ahora?"):
                path = _mobile_generate_pdf_valorizado_record(self, item, open_after=False)
        _mobile_open_file(path)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_OPEN_PDF_VALORIZADO", exc)
        messagebox.showerror("App móvil", f"No se pudo abrir el PDF valorizado:\n{exc}")


def _mobile_generate_pdf_record(self, item: dict[str, Any], open_after: bool = False) -> str:
    """Genera PDF del documento móvil con firma, sin precios visibles y en carpeta compartida.

    V08:
    - Las órdenes móviles usan la misma estructura visual de la orden de servicio de PC.
    - El bloque de firma dice "Recibí conforme".
    - No se muestran precios, subtotales, IVA ni total en el PDF.
    - Se guarda en la carpeta compartida central si está configurada.
    """
    collection = item.get("coleccion")
    data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
    tipo = item.get("tipo") or ("orden" if collection == "ordenes_servicio" else "remito")
    tipo = "remito" if _txt(tipo).lower() == "remito" else "orden"
    try:
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.lib import colors
    except Exception as exc:
        raise RuntimeError(f"ReportLab no está disponible para generar PDF: {exc}")

    def esc(s: Any) -> str:
        return str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def fmt_qty(v: Any) -> str:
        try:
            n = float(v or 0)
            if abs(n - int(n)) < 0.00001:
                return str(int(n))
            return (f"{n:.2f}").replace(".", ",")
        except Exception:
            return _txt(v)

    out_dir = _mobile_pdf_output_dir(self, tipo, rec)
    numero = _record_numero(rec) or _txt(rec.get("mobile_entity_id")) or _now().replace(":", "")
    cliente = _record_cliente(rec, "remito" if tipo == "remito" else "orden")
    fecha_safe = _mobile_safe_filename(_record_fecha(rec).replace("/", "-"))
    if tipo == "orden":
        filename = f"CONSTANCIA_OS_MOVIL_{_mobile_safe_filename(numero)}_{_mobile_safe_filename(cliente)}_{fecha_safe}.pdf"
    else:
        filename = f"CONSTANCIA_REMITO_MOVIL_{_mobile_safe_filename(numero)}_{_mobile_safe_filename(cliente)}_{fecha_safe}.pdf"
    path = os.path.join(out_dir, filename)

    styles = getSampleStyleSheet()
    normal = ParagraphStyle("MobileNormal", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=11)
    small = ParagraphStyle("MobileSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10)
    bold = ParagraphStyle("MobileBold", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=11)
    title = ParagraphStyle("MobileTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=15, leading=18, alignment=1)
    note = ParagraphStyle("MobileNote", parent=styles["Normal"], fontName="Helvetica", fontSize=7.5, leading=9, textColor=colors.HexColor("#5b6770"))
    # V09: ReportLab abre las imágenes recién durante doc.build().
    # No se pueden borrar las firmas temporales dentro de _signature_block(),
    # porque el objeto Image conserva la ruta y la lee más tarde.
    _firma_temp_paths: list[str] = []

    def _logo_cell() -> Any:
        try:
            mod = __import__("gv_core_config")
            ruta_recurso = getattr(mod, "ruta_recurso", None)
            logo_archivo = getattr(mod, "LOGO_ARCHIVO", "logo_varitambo.png")
            logo_path = ruta_recurso(logo_archivo) if callable(ruta_recurso) else ""
            if logo_path and os.path.exists(logo_path):
                return Image(logo_path, width=48 * mm, height=15 * mm, kind="proportional")
        except Exception:
            pass
        return ""

    def _empresa_text() -> str:
        try:
            mod = __import__("gv_core_config")
            nombre = _txt(getattr(mod, "EMPRESA_NOMBRE", "VARITAMBO")) or "VARITAMBO"
            lineas = list(getattr(mod, "EMPRESA_LINEAS", []) or [])
        except Exception:
            nombre = "VARITAMBO"
            lineas = []
        if not lineas:
            lineas = [
                "Titular: José M. Meinardi",
                "CUIT: 20-40572762-6",
                "Dirección: Mitre 143, Las Varillas; Córdoba",
                "Tel: 351-8107237 / 353-5668395",
                "Email: varitambojosemeinardi@gmail.com",
            ]
        return f"<b>{esc(nombre)}</b><br/>" + "<br/>".join(esc(x) for x in lineas)

    def _kv(label: str, key: str) -> list[Any]:
        return [Paragraph(f"<b>{esc(label)}</b>", small), Paragraph(esc(rec.get(key, "")), small)]

    def _kv_row(label1: str, key1: str, label2: str = "", key2: str = "") -> list[Any]:
        left = _kv(label1, key1)
        right = _kv(label2, key2) if label2 else ["", ""]
        return left + right

    def _signature_block() -> list[Any]:
        block: list[Any] = [Spacer(1, 9 * mm), Paragraph("<b>Recibí conforme</b>", bold)]
        sig_path = _mobile_signature_temp_file(_txt(rec.get("mobile_firma_base64") or rec.get("firma_base64")))
        if sig_path and os.path.exists(sig_path):
            _firma_temp_paths.append(sig_path)
            block.append(Image(sig_path, width=85 * mm, height=34 * mm, kind="proportional"))
        else:
            block.append(Spacer(1, 22 * mm))
            block.append(Paragraph("Firma: __________________________________________", normal))
        aclaracion = _txt(rec.get("mobile_aclaracion_firma") or rec.get("aclaracion_firma"))
        nombre_firma = _txt(rec.get("mobile_firma_nombre"))
        doc_firma = _txt(rec.get("mobile_firma_documento"))
        if not nombre_firma and aclaracion:
            nombre_firma = aclaracion.split(" - ")[0].strip()
        if not doc_firma and aclaracion:
            m = re.search(r"(?:Doc\.|DNI|Documento)\s*[:.]?\s*(\d+)", aclaracion, re.I)
            doc_firma = m.group(1) if m else ""
        block.append(Paragraph(f"Nombre: {esc(nombre_firma) if nombre_firma else '____________________________'}", normal))
        block.append(Paragraph(f"Documento: {esc(doc_firma) if doc_firma else '____________________________'}", normal))
        block.append(Paragraph("Firma electrónica/manuscrita capturada desde la app móvil.", note))
        return block

    story: list[Any] = []
    if tipo == "orden":
        header = Table([[_logo_cell(), Paragraph(_empresa_text(), normal), Paragraph(f"<b>ORDEN DE SERVICIO</b><br/><br/>N° {esc(numero)}<br/>Fecha: {esc(_record_fecha(rec))}<br/>Estado: {esc(_txt(rec.get('estado') or '-'))}", normal)]], colWidths=[52 * mm, 82 * mm, 48 * mm])
        header.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.8, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        story.append(header)
        story.append(Spacer(1, 8))

        datos = [
            _kv_row("Cliente", "cliente", "Domicilio", "domicilio"),
            _kv_row("Código postal", "codigo_postal", "Localidad", "localidad"),
            _kv_row("Teléfono", "telefono", "Provincia", "provincia"),
            _kv_row("Ubicación del tambo", "ubicacion_tambo", "Usina remitente", "usina_remitente"),
            _kv_row("Tambo N°", "tambo_numero", "Día y hora", "dia_hora"),
        ]
        t_datos = Table(datos, colWidths=[36 * mm, 55 * mm, 32 * mm, 59 * mm])
        t_datos.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
            ("BACKGROUND", (2, 0), (2, -1), colors.whitesmoke),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(Paragraph("<b>Datos del cliente / tambo</b>", bold))
        story.append(t_datos)
        story.append(Spacer(1, 8))

        equipo = [
            _kv_row("Características del equipo y marca", "equipo_marca", "Unidades de ordeño", "unidades_ordeno"),
            _kv_row("Tipo de bomba", "tipo_bomba", "Tipo de pulsado", "tipo_pulsado"),
            [Paragraph("<b>Características de unidades de ordeño</b>", small), Paragraph(esc(rec.get("caracteristicas_unidades", "")), small), "", ""],
        ]
        t_equipo = Table(equipo, colWidths=[52 * mm, 39 * mm, 32 * mm, 59 * mm])
        t_equipo.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
            ("SPAN", (1, 2), (3, 2)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
            ("BACKGROUND", (2, 0), (2, 1), colors.whitesmoke),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(Paragraph("<b>Características del equipo</b>", bold))
        story.append(t_equipo)
        story.append(Spacer(1, 8))

        rep_rows = [[Paragraph("<b>Código</b>", small), Paragraph("<b>Descripción</b>", small), Paragraph("<b>Cant.</b>", small)]]
        for r in _record_items(rec, "orden"):
            rep_rows.append([
                Paragraph(esc(r.get("codigo", "")), small),
                Paragraph(esc(r.get("descripcion", "")), small),
                Paragraph(fmt_qty(r.get("cantidad", 0)), small),
            ])
        if len(rep_rows) == 1:
            rep_rows.append(["", Paragraph("Sin repuestos cargados", small), ""])
        t_rep = Table(rep_rows, colWidths=[28 * mm, 126 * mm, 28 * mm], repeatRows=1)
        t_rep.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
            ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
            ("ALIGN", (2, 1), (2, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(Paragraph("<b>Detalle de repuestos</b>", bold))
        story.append(t_rep)
        story.append(Spacer(1, 8))

        def _text_box(title_text: str, body_text: str) -> Table:
            body = esc(body_text).replace("\n", "<br/>") or "-"
            tbl = Table([[Paragraph(f"<b>{esc(title_text)}</b>", small)], [Paragraph(body, normal)]], colWidths=[182 * mm])
            tbl.setStyle(TableStyle([
                ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
                ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))
            return tbl

        story.append(_text_box("Detalle de mano de obra", str(rec.get("detalle_mano_obra") or "")))
        story.append(Spacer(1, 6))
        story.append(_text_box("Observaciones", str(rec.get("observaciones") or "")))
        story.extend(_signature_block())
    else:
        # Remito móvil: mantiene formato corporativo simple, sin precios visibles y con recibí conforme.
        def _build_remito_story(copy_label: str) -> list[Any]:
            local: list[Any] = []
            header = Table([[_logo_cell(), Paragraph(_empresa_text(), normal), Paragraph(f"<b>REMITO</b><br/><br/>Copia: {esc(copy_label)}<br/>N° {esc(numero)}<br/>Fecha: {esc(_record_fecha(rec))}<br/>Estado: {esc(_txt(rec.get('estado') or '-'))}", normal)]], colWidths=[52 * mm, 82 * mm, 48 * mm])
            header.setStyle(TableStyle([
                ("BOX", (0, 0), (-1, -1), 0.8, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            local.append(header)
            local.append(Spacer(1, 8))
            cliente_rows = [
                [Paragraph("<b>Cliente</b>", small), Paragraph(esc(cliente), small)],
                [Paragraph("<b>CUIT</b>", small), Paragraph(esc(rec.get("cliente_cuit", "-")), small)],
                [Paragraph("<b>Teléfono</b>", small), Paragraph(esc(rec.get("cliente_telefono", "-")), small)],
                [Paragraph("<b>Dirección</b>", small), Paragraph(esc(rec.get("cliente_direccion", "-")), small)],
                [Paragraph("<b>Observaciones</b>", small), Paragraph(esc(rec.get("observaciones", "-")).replace("\n", "<br/>"), small)],
            ]
            cliente_tbl = Table(cliente_rows, colWidths=[32 * mm, 150 * mm])
            cliente_tbl.setStyle(TableStyle([
                ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
                ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]))
            local.append(cliente_tbl)
            local.append(Spacer(1, 6))
            rows = [[Paragraph("<b>Código</b>", small), Paragraph("<b>Descripción</b>", small), Paragraph("<b>Unidad</b>", small), Paragraph("<b>Cant.</b>", small)]]
            for r in _record_items(rec, "remito"):
                rows.append([
                    Paragraph(esc(r.get("codigo", "")), small),
                    Paragraph(esc(r.get("descripcion", "")), small),
                    Paragraph(esc(r.get("unidad", "UNIDAD")), small),
                    Paragraph(fmt_qty(r.get("cantidad", 0)), small),
                ])
            if len(rows) == 1:
                rows.append(["", Paragraph("Sin ítems cargados", small), "", ""])
            tbl = Table(rows, colWidths=[28 * mm, 104 * mm, 26 * mm, 24 * mm], repeatRows=1)
            tbl.setStyle(TableStyle([
                ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
                ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                ("ALIGN", (3, 1), (3, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]))
            local.append(Paragraph("<b>Detalle de entrega</b>", bold))
            local.append(tbl)
            local.extend(_signature_block())
            local.append(Spacer(1, 3 * mm))
            local.append(Paragraph("Documento interno de entrega / remito. No reemplaza comprobante fiscal.", note))
            return local
        for ix, copy_label in enumerate(("ORIGINAL", "DUPLICADO")):
            if ix:
                story.append(PageBreak())
            story.extend(_build_remito_story(copy_label))

    try:
        SimpleDocTemplate(path, pagesize=A4, rightMargin=14*mm, leftMargin=14*mm, topMargin=12*mm, bottomMargin=14*mm).build(story)
    finally:
        for _tmp_firma in _firma_temp_paths:
            try:
                if _tmp_firma and os.path.exists(_tmp_firma):
                    os.remove(_tmp_firma)
            except Exception:
                pass
    rec["pdf_path"] = path
    rec["mobile_pdf_constancia_path"] = path
    rec["mobile_constancia_pdf_path"] = path
    rec["mobile_pdf_constancia_filename"] = os.path.basename(path)
    rec["mobile_pdf_constancia_tipo_carpeta"] = MOBILE_OS_CONSTANCIA_FOLDER if tipo == "orden" else "REMITOS/APP_MOVIL"
    rec["mobile_pdf_pending"] = False
    rec["mobile_pdf_generado_at"] = _now()
    rec["mobile_pdf_generado_por"] = _actor(self)
    rec["mobile_pdf_sin_precios_visibles"] = True
    rec["mobile_pdf_guardado_en_compartida"] = True
    rec["updated_at"] = _now()
    rec["updated_by"] = _actor(self)
    if tipo == "remito":
        rec["mostrar_precios_pdf"] = False
        rec["usar_precios"] = True
    _save_repo_collection(self, collection, data)
    _mobile_register_generated_pdf(self, rec, tipo, path)
    try:
        _mobile_panel_refresh(self, silent=True)
    except Exception:
        pass
    if open_after:
        _mobile_open_file(path)
    return path

def _mobile_panel_generate_pdf(self, open_after: bool = True) -> None:
    item = _selected_doc(self)
    if not item:
        return
    try:
        path = _mobile_generate_pdf_record(self, item, open_after=open_after)
        messagebox.showinfo("App móvil", f"PDF generado correctamente:\n{path}")
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_GENERATE_PDF", exc)
        messagebox.showerror("App móvil", f"No se pudo generar el PDF:\n{exc}")


def _mobile_panel_open_pdf(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    rec = item.get("record") or {}
    path = _txt(rec.get("pdf_path"))
    try:
        path = _mobile_resolve_existing_file(self, path, kind="pdf")
        if not path or not os.path.exists(path):
            if messagebox.askyesno("App móvil", "Este documento no tiene PDF firmado/constancia o no se encontró.\n¿Generarlo ahora con la firma?"):
                path = _mobile_generate_pdf_record(self, item, open_after=False)
        _mobile_open_file(path)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_OPEN_PDF", exc)
        messagebox.showerror("App móvil", f"No se pudo abrir el PDF firmado/constancia:\n{exc}")


def _mobile_panel_show_signature(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    rec = item.get("record") or {}
    sig = _txt(rec.get("mobile_firma_base64") or rec.get("firma_base64"))
    data = _mobile_decode_signature(sig)
    if not data:
        messagebox.showinfo("App móvil", "Este documento no tiene firma cargada.")
        return
    try:
        from PIL import Image, ImageTk
        import io
        img = Image.open(io.BytesIO(data))
        img.thumbnail((760, 300))
        win = tk.Toplevel(self)
        win.title("Firma capturada desde app móvil")
        win.geometry("820x430")
        ttk.Label(win, text=f"Cliente: {_record_cliente(rec, item.get('tipo'))}\nDocumento: {_record_numero(rec)}", anchor="w").pack(fill="x", padx=10, pady=10)
        photo = ImageTk.PhotoImage(img)
        lbl = ttk.Label(win, image=photo)
        lbl.image = photo
        lbl.pack(fill="both", expand=True, padx=10, pady=8)
        aclaracion = _txt(rec.get("mobile_aclaracion_firma") or rec.get("aclaracion_firma"))
        nombre_firma = _txt(rec.get("mobile_firma_nombre"))
        doc_firma = _txt(rec.get("mobile_firma_documento"))
        if not nombre_firma and aclaracion:
            nombre_firma = aclaracion.split(" - ")[0].strip()
        if not doc_firma and aclaracion:
            m = re.search(r"(?:Doc\.|DNI|Documento)\s*[:.]?\s*(\d+)", aclaracion, re.I)
            doc_firma = m.group(1) if m else ""
        ttk.Label(win, text=f"Nombre: {nombre_firma or '-'}    Documento: {doc_firma or '-'}").pack(fill="x", padx=10, pady=(0,10))
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_SHOW_SIGNATURE", exc)
        messagebox.showerror("App móvil", f"No se pudo mostrar la firma:\n{exc}")


def _mobile_panel_open_adjuntos(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    rec = item.get("record") or {}
    tipo = item.get("tipo") or ""
    folder = _txt(rec.get("adjuntos_carpeta"))
    adjuntos = rec.get("adjuntos") if isinstance(rec.get("adjuntos"), list) else []
    try:
        resolved_folder = _mobile_resolve_existing_folder(self, folder, rec, tipo)
        if resolved_folder and os.path.isdir(resolved_folder):
            _mobile_open_file(resolved_folder)
            return
        # Si no hay carpeta pero hay paths individuales, abre el primero existente/resuelto.
        for adj in adjuntos:
            if isinstance(adj, dict):
                path = _txt(adj.get("path"))
                resolved = _mobile_resolve_existing_file(self, path, kind="general")
                if resolved and os.path.exists(resolved):
                    _mobile_open_file(os.path.dirname(resolved))
                    return
        msg = "Este documento no tiene fotos/adjuntos sincronizados o no se encontró la carpeta.\n\n"
        if folder:
            msg += f"Ruta registrada:\n{folder}"
        messagebox.showinfo("App móvil", msg)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_OPEN_ADJUNTOS", exc)
        messagebox.showerror("App móvil", f"No se pudieron abrir los adjuntos:\n{exc}")


def _mobile_product_find(self, item: dict[str, Any]) -> dict[str, Any] | None:
    """Busca el producto real de stock para una línea móvil.

    V11: se reutiliza primero la búsqueda central de stock, que contempla
    codigo_interno/codigo/codigo_barras/descripción. En V10 solo se comparaba
    contra algunas claves y por eso muchos ítems de listas de precios no
    descontaban stock aunque el producto existiera.
    """
    productos = _mobile_load_collection(self, "productos", {"_meta": {"next_id": 1}, "items": []})
    try:
        from gv_core_services import _producto_buscar_para_stock
        prod = _producto_buscar_para_stock(
            self,
            producto_id=item.get("producto_id"),
            codigo=_txt(item.get("codigo")),
            descripcion=_txt(item.get("descripcion")),
        )
        if isinstance(prod, dict):
            return prod
    except Exception:
        pass

    rows = productos.get("items", []) if isinstance(productos, dict) else []
    pid = 0
    try:
        pid = int(float(str(item.get("producto_id") or 0)))
    except Exception:
        pid = 0
    codigo_norm = re.sub(r"\s+", "", _txt(item.get("codigo")).lower())
    desc = _txt(item.get("descripcion")).lower()

    for prod in rows if isinstance(rows, list) else []:
        if not isinstance(prod, dict):
            continue
        try:
            if pid > 0 and int(prod.get("id") or 0) == pid:
                return prod
        except Exception:
            pass

    if codigo_norm:
        for prod in rows if isinstance(rows, list) else []:
            codigos = (
                prod.get("codigo"),
                prod.get("codigo_interno"),
                prod.get("codigo_barras"),
                prod.get("sku"),
            )
            for raw in codigos:
                if re.sub(r"\s+", "", _txt(raw).lower()) == codigo_norm:
                    return prod

    if desc:
        exact = []
        for prod in rows if isinstance(rows, list) else []:
            pdesc = _txt(prod.get("descripcion") or prod.get("nombre")).lower()
            if pdesc == desc:
                exact.append(prod)
        if len(exact) == 1:
            return exact[0]
    return None

def _mobile_stock_actual(self, producto_id: int) -> float:
    try:
        from gv_core_services import stock_get_actual
        return float(stock_get_actual(self, producto_id) or 0)
    except Exception:
        pass
    root = _mobile_load_collection(self, "stock_movimientos", {"_meta": {"next_id": 1}, "movs": []})
    total = 0.0
    for mov in list((root or {}).get("movs") or []):
        try:
            if int(mov.get("producto_id") or 0) == int(producto_id):
                total += float(mov.get("cantidad") or 0)
        except Exception:
            pass
    return total


def _mobile_recalcular_producto(self, producto_id: int) -> None:
    for mod_name in ("gv_core_services", "gestorfacturaa_pro03_paso3d"):
        try:
            mod = __import__(mod_name)
            fn = getattr(mod, "stock_recalcular_producto", None) or getattr(mod, "_stock_recalcular_producto", None)
            if callable(fn):
                fn(self, int(producto_id))
                return
        except Exception:
            pass


def _mobile_apply_stock_for_record(self, rec: dict[str, Any], tipo: str) -> dict[str, Any]:
    """Aplica stock de un documento móvil de forma reintentable.

    V11: usa la lógica central de stock y un origen por línea para no duplicar,
    pero también permite reintentar si antes falló por no encontrar productos.
    """
    if bool(rec.get("mobile_stock_aplicado")):
        return {"applied": 0, "warnings": ["Stock ya estaba aplicado para este documento móvil."]}

    _mobile_load_collection(self, "productos", {"_meta": {"next_id": 1}, "items": []})
    stock = _mobile_load_collection(self, "stock_movimientos", {"_meta": {"next_id": 1}, "movs": []})
    if not isinstance(stock, dict):
        stock = {"_meta": {"next_id": 1}, "movs": []}
    stock.setdefault("_meta", {}).setdefault("next_id", 1)
    stock.setdefault("movs", [])
    setattr(self, "stock_movimientos", stock)

    rows = _record_items(rec, "orden" if tipo == "orden" else "remito")
    mov_ids: list[int] = []
    warnings: list[str] = []
    now = _now()
    numero = _record_numero(rec)
    fecha = _record_fecha(rec) or now[:10]
    doc_uid = _txt(rec.get("uid") or rec.get("id") or rec.get("mobile_entity_id") or numero)
    origen_tipo_base = "ORDEN_SERVICIO" if tipo == "orden" else "REMITO"

    for idx, row in enumerate(rows, start=1):
        if not isinstance(row, dict):
            continue
        try:
            qty = abs(float(row.get("cantidad") or 0))
        except Exception:
            qty = 0.0
        if qty <= 0:
            continue

        prod = _mobile_product_find(self, row)
        if not isinstance(prod, dict):
            code = _txt(row.get("codigo") or row.get("descripcion"))
            if code:
                warnings.append(f"Ítem {idx} {code}: no existe en Productos; no descuenta stock.")
            row["stock_aplicado"] = False
            continue

        try:
            pid = int(prod.get("id") or 0)
        except Exception:
            pid = 0
        if pid <= 0:
            warnings.append(f"Ítem {idx}: producto inválido; no descuenta stock.")
            row["stock_aplicado"] = False
            continue

        origen_id_linea = f"mobile:{doc_uid}:{idx}"
        try:
            from gv_core_services import _stock_origin_movimientos, _stock_agregar_movimiento_operacion
            existentes = _stock_origin_movimientos(self, origen_tipo_base, origen_id_linea)
            if existentes:
                mov = existentes[0]
            else:
                mov = _stock_agregar_movimiento_operacion(
                    self,
                    producto=prod,
                    tipo="SALIDA",
                    cantidad=qty,
                    fecha=fecha,
                    motivo=f"{'ORDEN DE SERVICIO' if tipo == 'orden' else 'REMITO'} {numero} - app móvil",
                    obs=_txt(row.get("descripcion")),
                    origen_tipo=origen_tipo_base,
                    origen_id=origen_id_linea,
                )
                try:
                    mov["origen_mobile"] = True
                    mov["origen_documento_uid"] = doc_uid
                    mov["origen_numero"] = numero
                    mov["origen_linea"] = idx
                except Exception:
                    pass
        except Exception:
            # Fallback directo si no está disponible el servicio central.
            prev = _mobile_stock_actual(self, pid)
            final = prev - qty
            mov_id = int(stock.setdefault("_meta", {}).get("next_id", 1) or 1)
            stock["_meta"]["next_id"] = mov_id + 1
            mov = {
                "id": mov_id,
                "producto_id": pid,
                "tipo": "SALIDA",
                "fecha": fecha,
                "cantidad": -qty,
                "motivo": f"{'ORDEN DE SERVICIO' if tipo == 'orden' else 'REMITO'} {numero} - app móvil",
                "obs": _txt(row.get("descripcion")),
                "stock_previo": prev,
                "stock_final": final,
                "creado": now,
                "actualizado": now,
                "origen_tipo": origen_tipo_base,
                "origen_id": origen_id_linea,
                "origen_mobile": True,
                "origen_documento_uid": doc_uid,
                "origen_numero": numero,
                "origen_linea": idx,
            }
            stock.setdefault("movs", []).append(mov)

        try:
            mov_id = int(mov.get("id") or 0)
        except Exception:
            mov_id = 0
        row["producto_id"] = pid
        row["stock_aplicado"] = True
        row["stock_mov_id"] = mov_id
        if mov_id and mov_id not in mov_ids:
            mov_ids.append(mov_id)

    if tipo == "orden":
        rec["repuestos"] = rows
        rec["stock"] = {"aplicado": bool(mov_ids), "movimientos": mov_ids, "warnings": warnings, "actualizado_at": now, "origen": "panel_movil"}
    else:
        rec["items"] = rows
        rec["stock_mov_ids"] = list(dict.fromkeys(list(rec.get("stock_mov_ids") or []) + mov_ids))

    rec["mobile_stock_aplicado"] = bool(mov_ids)
    rec["mobile_stock_aplicado_at"] = now if mov_ids else _txt(rec.get("mobile_stock_aplicado_at"))
    rec["mobile_stock_warnings"] = warnings
    rec["mobile_stock_mov_ids"] = mov_ids
    setattr(self, "stock_movimientos", stock)
    return {"applied": len(mov_ids), "warnings": warnings}

def _mobile_cliente_key_for_record(self, rec: dict[str, Any], tipo: str) -> str:
    """Devuelve la misma clave de cliente que usa Cuenta Corriente.

    V11: si el cliente no tiene CUIT, usa/crea el _uid interno mediante
    _cli_key_for_record(ensure=True) y guarda clientes si se generó. Esto evita
    que la deuda se cree en una clave distinta y no se vea al abrir la cuenta
    corriente del cliente.
    """
    nombre = _txt(rec.get("cliente_nombre") or rec.get("cliente") or rec.get("nombre_cliente"))
    mobile_key = _txt(rec.get("cliente_key") or rec.get("cliente_id"))
    mobile_key_digits = re.sub(r"\D+", "", mobile_key)

    clientes = _mobile_load_collection(self, "clientes", [])
    if isinstance(clientes, list):
        candidates = []
        for idx, c in enumerate(clientes):
            if not isinstance(c, dict):
                continue
            nm = _txt(c.get("nombre") or c.get("razon_social") or c.get("cliente_nombre"))
            cuit_digits = re.sub(r"\D+", "", _txt(c.get("cuit")))
            variants = {
                _txt(c.get("id")),
                _txt(c.get("_uid")),
                _txt(c.get("uid")),
                _txt(c.get("cliente_key")),
                cuit_digits,
                f"cuit:{cuit_digits}" if cuit_digits else "",
                f"idx:{idx}:{nm}" if nm else "",
                f"nombre:{nm.lower()}" if nm else "",
            }
            match = False
            if mobile_key and mobile_key in variants:
                match = True
            if mobile_key_digits and cuit_digits and mobile_key_digits == cuit_digits:
                match = True
            if nombre and nm and nm.lower() == nombre.lower():
                match = True
            if match:
                candidates.append(c)
        if len(candidates) == 1:
            c = candidates[0]
            try:
                fn = getattr(self, "_cli_key_for_record", None)
                if callable(fn):
                    key = _txt(fn(c, ensure=True))
                    # Si se creó _uid para un cliente sin CUIT, persistimos clientes.
                    try:
                        saver = getattr(self, "_repo_save_clientes", None)
                        if callable(saver):
                            saver(clientes)
                        else:
                            generic = getattr(self, "_repo_save_collection", None)
                            if callable(generic):
                                generic("clientes", clientes)
                    except Exception:
                        pass
                    if key:
                        return key
            except Exception:
                pass
            cuit_digits = re.sub(r"\D+", "", _txt(c.get("cuit")))
            return cuit_digits or _txt(c.get("_uid") or c.get("uid") or c.get("id") or mobile_key or nombre)

    digits = re.sub(r"\D+", "", mobile_key)
    if digits:
        return digits
    return mobile_key or nombre

def _mobile_apply_ctacte_for_record(self, rec: dict[str, Any], tipo: str) -> dict[str, Any]:
    if bool(rec.get("mobile_ctacte_aplicado")):
        return {"applied": False, "warnings": ["Cuenta corriente ya estaba aplicada para este documento móvil."]}
    if not _mobile_record_valorizada(rec, tipo):
        return {"applied": False, "warnings": ["Primero tenés que valorizar el documento móvil."]}
    totals = _mobile_recalcular_totales_record(rec, tipo)
    total = float(totals.get("total") or _record_total(rec) or 0)
    if total <= 0:
        return {"applied": False, "warnings": ["Total valorizado cero; no se aplicó cuenta corriente."]}

    resumenes = _mobile_load_collection(self, "resumenes", {"_meta": {"next_stmt_num": 1, "next_item_id": 1}, "clientes": {}})
    if not isinstance(resumenes, dict):
        resumenes = {"_meta": {"next_stmt_num": 1, "next_item_id": 1}, "clientes": {}}
    meta = resumenes.setdefault("_meta", {})
    meta.setdefault("next_stmt_num", 1)
    meta.setdefault("next_item_id", 1)
    clientes = resumenes.setdefault("clientes", {})
    if not isinstance(clientes, dict):
        clientes = {}
        resumenes["clientes"] = clientes

    key = _mobile_cliente_key_for_record(self, rec, tipo)
    if not key:
        return {"applied": False, "warnings": ["Cliente sin clave; no se aplicó cuenta corriente."]}
    obj = clientes.setdefault(key, {"saldo_base": 0.0, "iva_pct": 0.0, "items": [], "stmts": []})
    if not isinstance(obj, dict):
        obj = {"saldo_base": 0.0, "iva_pct": 0.0, "items": [], "stmts": []}
        clientes[key] = obj
    items = obj.setdefault("items", [])
    if not isinstance(items, list):
        items = []
        obj["items"] = items

    doc_uid = _txt(rec.get("uid") or rec.get("id") or rec.get("mobile_entity_id"))
    # Evita duplicar si se reintenta después de un error de guardado/interfaz.
    for it in items:
        if not isinstance(it, dict):
            continue
        if _txt(it.get("origen_mobile_id")) and _txt(it.get("origen_mobile_id")) == _txt(rec.get("mobile_entity_id")):
            rec["mobile_ctacte_aplicado"] = True
            rec["mobile_ctacte_item_id"] = it.get("id")
            return {"applied": True, "item_id": it.get("id"), "warnings": ["La cuenta corriente ya tenía este documento; se vinculó sin duplicar."]}
        if doc_uid and (_txt(it.get("origen_orden_uid")) == doc_uid or _txt(it.get("origen_remito_id")) == doc_uid):
            rec["mobile_ctacte_aplicado"] = True
            rec["mobile_ctacte_item_id"] = it.get("id")
            return {"applied": True, "item_id": it.get("id"), "warnings": ["La cuenta corriente ya tenía este documento; se vinculó sin duplicar."]}

    item_id = int(meta.get("next_item_id", 1) or 1)
    meta["next_item_id"] = item_id + 1
    origen_tipo = "ORDEN_SERVICIO" if tipo == "orden" else "REMITO"
    numero = _record_numero(rec)
    fecha = _record_fecha(rec)
    iva_pct_general = round((float(totals.get("iva") or 0) / max(float(totals.get("neto") or 0), 0.0001)) * 100, 2) if float(totals.get("neto") or 0) else 0.0
    new_item = {
        "id": item_id,
        "orden": numero if tipo == "orden" else "",
        "factura": "ORDEN SERVICIO" if tipo == "orden" else f"REMITO {numero}",
        "fecha": fecha,
        "monto": float(total),
        "iva_pct": float(iva_pct_general),
        "paid": False,
        "stmt_num": None,
        "auto_mobile": True,
        "origen_tipo": origen_tipo,
        "origen_mobile": True,
        "origen_mobile_id": _txt(rec.get("mobile_entity_id")),
        "origen_orden_uid": doc_uid if tipo == "orden" else "",
        "origen_remito_id": doc_uid if tipo == "remito" else "",
        "total_factura": float(total),
        "linked_recibo": None,
    }
    items.append(new_item)
    rec["mobile_ctacte_aplicado"] = True
    rec["mobile_ctacte_aplicado_at"] = _now()
    rec["mobile_ctacte_item_id"] = item_id
    rec["mobile_ctacte_cliente_key"] = key
    if tipo == "orden":
        rec["no_afectar_cuenta_corriente"] = False
        rec["cuenta_corriente"] = {"aplicado": True, "cliente_key": key, "item_id": item_id, "estado": "PENDIENTE", "origen": "panel_movil"}
    else:
        rec["modo"] = "CTACTE"
        rec["ctacte_item_ids"] = list(dict.fromkeys(list(rec.get("ctacte_item_ids") or []) + [item_id]))
    setattr(self, "resumenes", resumenes)
    return {"applied": True, "item_id": item_id, "cliente_key": key, "warnings": []}

def _mobile_float(value: Any, default: float = 0.0) -> float:
    try:
        if isinstance(value, str):
            value = value.strip().replace("$", "").replace(" ", "")
            if "," in value and "." in value:
                value = value.replace(".", "").replace(",", ".")
            else:
                value = value.replace(",", ".")
        return float(value or default)
    except Exception:
        return float(default)


def _mobile_item_price(row: dict[str, Any]) -> float:
    for key in ("precio_unitario", "precio_unit", "precio", "unit_price", "precio_con_iva", "precio_publico"):
        if row.get(key) not in (None, ""):
            return _mobile_float(row.get(key), 0.0)
    return 0.0


def _mobile_item_iva(row: dict[str, Any]) -> float:
    for key in ("iva_pct", "iva", "alicuota_iva"):
        if row.get(key) not in (None, ""):
            return _mobile_float(row.get(key), 0.0)
    return 0.0


def _mobile_item_qty(row: dict[str, Any]) -> float:
    return _mobile_float(row.get("cantidad"), 0.0)


def _mobile_record_valorizada(rec: dict[str, Any], tipo: str = "") -> bool:
    estado = _txt(rec.get("mobile_valorizacion_estado") or rec.get("valorizacion_estado")).lower()
    if estado in {"valorizada", "finalizada", "confirmada"}:
        return True
    if bool(rec.get("mobile_valorizada")):
        return True
    return False


def _mobile_record_valorizacion_label(rec: dict[str, Any], tipo: str = "") -> str:
    if bool(rec.get("mobile_integracion_finalizada")):
        return "Integrada"
    if _mobile_record_valorizada(rec, tipo):
        return "Valorizada"
    return "Pendiente"

def _mobile_record_ctacte_aplicada(rec: dict[str, Any]) -> bool:
    """True cuando la orden móvil ya quedó impactada en cuenta corriente.

    Para el flujo nuevo, una orden de app solo se considera terminada en oficina
    cuando fue cargada/guardada como orden normal, valorizada y con cargo en
    cuenta corriente. También contempla integraciones hechas desde versiones
    anteriores del panel móvil.
    """
    if bool(rec.get("mobile_ctacte_aplicado")):
        return True
    cc = rec.get("cuenta_corriente") if isinstance(rec.get("cuenta_corriente"), dict) else {}
    if bool(cc.get("aplicado")):
        return True
    estado = _txt(cc.get("estado")).upper()
    if estado in {"PENDIENTE", "APLICADO", "OK"} and int(cc.get("item_id") or 0) > 0:
        return True
    integ = rec.get("mobile_integracion_ctacte") if isinstance(rec.get("mobile_integracion_ctacte"), dict) else {}
    if bool(integ.get("applied")):
        return True
    return False


def _mobile_record_oficina_finalizada(rec: dict[str, Any], tipo: str = "") -> bool:
    """Estado visual verde: ya no queda trabajo pendiente de oficina.

    La regla pedida es estricta: verde solo cuando la orden móvil fue llevada
    al formulario normal, se valorizó/guardó y quedó en cuenta corriente.
    Mientras falte cualquiera de esos pasos, queda naranja.
    """
    if not isinstance(rec, dict):
        return False
    if _txt(tipo).lower() == "remito":
        return bool(rec.get("mobile_integracion_finalizada")) and (_mobile_record_ctacte_aplicada(rec) or bool(rec.get("facturado")))
    cargada = bool(rec.get("mobile_cargada_en_orden_pc")) or bool(rec.get("mobile_abierta_en_form_pc_at"))
    valorizada = _mobile_record_valorizada(rec, tipo)
    cc_ok = _mobile_record_ctacte_aplicada(rec)
    if cargada and valorizada and cc_ok:
        return True
    if bool(rec.get("mobile_integracion_finalizada")) and valorizada and cc_ok:
        return True
    return False


def _mobile_record_row_tag(rec: dict[str, Any], tipo: str = "") -> str:
    return "mobile_ok_oficina" if _mobile_record_oficina_finalizada(rec, tipo) else "mobile_pendiente_oficina"


def _mobile_recalcular_totales_record(rec: dict[str, Any], tipo: str) -> dict[str, float]:
    rows = _record_items(rec, "orden" if tipo == "orden" else "remito")
    neto = 0.0
    iva_total = 0.0
    total = 0.0
    for row in rows:
        if not isinstance(row, dict):
            continue
        qty = _mobile_item_qty(row)
        price = _mobile_item_price(row)
        iva_pct = _mobile_item_iva(row)
        subtotal = round(qty * price, 2)
        iva_imp = round(subtotal * iva_pct / 100.0, 2)
        line_total = round(subtotal + iva_imp, 2)
        row["precio_unitario"] = price
        row["precio_unit"] = price
        row["precio"] = price
        row["iva_pct"] = iva_pct
        row["subtotal_neto"] = subtotal
        row["iva_importe"] = iva_imp
        row["total"] = line_total
        neto += subtotal
        iva_total += iva_imp
        total += line_total
    if tipo == "orden":
        mano = _mobile_float(rec.get("mano_obra_precio"), 0.0)
        mano_iva_pct = _mobile_float(rec.get("mano_obra_iva_pct"), 0.0)
        mano_iva = round(mano * mano_iva_pct / 100.0, 2)
        rec["mano_obra_precio"] = mano
        rec["mano_obra_iva_pct"] = mano_iva_pct
        rec["mano_obra_iva_monto"] = mano_iva
        rec["mano_obra_total"] = round(mano + mano_iva, 2)
        neto += mano
        iva_total += mano_iva
        total += mano + mano_iva
        rec["repuestos"] = rows
    else:
        rec["items"] = rows
    rec["importe"] = round(neto, 2)
    rec["subtotal"] = round(neto, 2)
    rec["iva_monto"] = round(iva_total, 2)
    rec["total"] = round(total, 2)
    return {"neto": round(neto, 2), "iva": round(iva_total, 2), "total": round(total, 2)}


def _mobile_panel_valorizar(self) -> None:
    """Carga/confirmación de precios internos posterior a la constancia firmada.

    La constancia de campo queda sin precios visibles. Esta pantalla solo
    actualiza importes internos para cuenta corriente/facturación.
    """
    item = _selected_doc(self)
    if not item:
        return
    tipo = "remito" if _txt(item.get("tipo")).lower() == "remito" else "orden"
    collection = item.get("coleccion")
    try:
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
    except Exception as exc:
        messagebox.showerror("App móvil", f"No se pudo abrir la valorización:\n{exc}")
        return

    rows = _record_items(rec, "orden" if tipo == "orden" else "remito")
    if not isinstance(rows, list):
        rows = []
    # Se editan los mismos dicts para conservar producto_id, código y trazabilidad móvil.
    win = tk.Toplevel(self)
    win.title("Valorizar documento móvil")
    try:
        win.geometry("980x620")
        win.minsize(820, 500)
    except Exception:
        pass
    try:
        win.transient(self)
    except Exception:
        pass

    ttk.Label(
        win,
        text=(
            "La orden/remito firmado en campo queda como constancia SIN PRECIOS. "
            "Acá cargás o confirmás los precios internos para cuenta corriente, resumen o facturación."
        ),
        anchor="w",
        wraplength=920,
    ).pack(fill="x", padx=10, pady=(10, 6))

    info = ttk.LabelFrame(win, text="Documento")
    info.pack(fill="x", padx=10, pady=(0, 8))
    ttk.Label(info, text=f"Tipo: {'Orden de servicio' if tipo == 'orden' else 'Remito'}").grid(row=0, column=0, sticky="w", padx=8, pady=3)
    ttk.Label(info, text=f"Número: {_record_numero(rec)}").grid(row=0, column=1, sticky="w", padx=8, pady=3)
    ttk.Label(info, text=f"Cliente: {_record_cliente(rec, 'remito' if tipo == 'remito' else 'orden')}").grid(row=0, column=2, sticky="w", padx=8, pady=3)
    total_var = tk.StringVar(value="")
    ttk.Label(info, textvariable=total_var, font=("Segoe UI", 9, "bold")).grid(row=1, column=0, columnspan=3, sticky="w", padx=8, pady=3)

    box = ttk.LabelFrame(win, text="Repuestos / ítems")
    box.pack(fill="both", expand=True, padx=10, pady=(0, 8))
    cols = ("idx", "codigo", "descripcion", "cantidad", "precio", "iva", "total")
    tree = ttk.Treeview(box, columns=cols, show="headings", height=10)
    headings = [
        ("idx", "#", 42),
        ("codigo", "Código", 110),
        ("descripcion", "Descripción", 390),
        ("cantidad", "Cant.", 75),
        ("precio", "Precio interno", 120),
        ("iva", "IVA %", 70),
        ("total", "Total", 120),
    ]
    for col, title, width in headings:
        tree.heading(col, text=title)
        tree.column(col, width=width, anchor="w")
    vsb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")

    mano_frame = ttk.LabelFrame(win, text="Mano de obra")
    mano_precio_var = tk.StringVar(value=str(_mobile_float(rec.get("mano_obra_precio"), 0.0)).replace(".", ","))
    mano_iva_var = tk.StringVar(value=str(_mobile_float(rec.get("mano_obra_iva_pct"), 0.0)).replace(".", ","))
    if tipo == "orden":
        mano_frame.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Label(mano_frame, text="Detalle:").grid(row=0, column=0, sticky="nw", padx=8, pady=4)
        ttk.Label(mano_frame, text=_txt(rec.get("detalle_mano_obra") or rec.get("observaciones") or "-"), wraplength=620).grid(row=0, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(mano_frame, text="Precio interno mano de obra:").grid(row=1, column=0, sticky="w", padx=8, pady=4)
        ttk.Entry(mano_frame, textvariable=mano_precio_var, width=16).grid(row=1, column=1, sticky="w", padx=8, pady=4)
        ttk.Label(mano_frame, text="IVA %:").grid(row=1, column=2, sticky="w", padx=8, pady=4)
        ttk.Entry(mano_frame, textvariable=mano_iva_var, width=10).grid(row=1, column=3, sticky="w", padx=8, pady=4)

    def _refresh_tree() -> None:
        for iid in tree.get_children():
            tree.delete(iid)
        tmp_neto = tmp_iva = tmp_total = 0.0
        for pos, row in enumerate(rows):
            if not isinstance(row, dict):
                continue
            qty = _mobile_item_qty(row)
            price = _mobile_item_price(row)
            iva_pct = _mobile_item_iva(row)
            subtotal = round(qty * price, 2)
            iva_imp = round(subtotal * iva_pct / 100.0, 2)
            line_total = round(subtotal + iva_imp, 2)
            tmp_neto += subtotal
            tmp_iva += iva_imp
            tmp_total += line_total
            tree.insert("", "end", iid=f"row_{pos}", values=(
                pos + 1,
                _txt(row.get("codigo")),
                _txt(row.get("descripcion")),
                _txt(row.get("cantidad")),
                _money(price),
                _txt(iva_pct).replace(".", ","),
                _money(line_total),
            ))
        if tipo == "orden":
            mano = _mobile_float(mano_precio_var.get(), 0.0)
            mano_iva_pct = _mobile_float(mano_iva_var.get(), 0.0)
            mano_iva = round(mano * mano_iva_pct / 100.0, 2)
            tmp_neto += mano
            tmp_iva += mano_iva
            tmp_total += mano + mano_iva
        total_var.set(f"Valorización interna: Neto ${_money(tmp_neto)} | IVA ${_money(tmp_iva)} | Total ${_money(tmp_total)}")

    def _selected_row_index() -> int | None:
        sel = tree.selection()
        if not sel:
            messagebox.showinfo("Valorizar", "Seleccioná un ítem.", parent=win)
            return None
        try:
            return int(str(sel[0]).split("_", 1)[1])
        except Exception:
            return None

    def _editar_precio() -> None:
        pos = _selected_row_index()
        if pos is None or pos < 0 or pos >= len(rows):
            return
        row = rows[pos]
        price = simpledialog.askstring(
            "Precio interno",
            f"Precio unitario para:\n{_txt(row.get('descripcion'))}",
            initialvalue=str(_mobile_item_price(row)).replace(".", ","),
            parent=win,
        )
        if price is None:
            return
        iva = simpledialog.askstring(
            "IVA interno",
            "IVA % para este ítem",
            initialvalue=str(_mobile_item_iva(row)).replace(".", ","),
            parent=win,
        )
        if iva is None:
            return
        row["precio_unitario"] = _mobile_float(price, 0.0)
        row["iva_pct"] = _mobile_float(iva, 0.0)
        _refresh_tree()

    def _poner_cero() -> None:
        pos = _selected_row_index()
        if pos is None or pos < 0 or pos >= len(rows):
            return
        rows[pos]["precio_unitario"] = 0.0
        rows[pos]["iva_pct"] = 0.0
        _refresh_tree()

    def _guardar() -> None:
        if tipo == "orden":
            rec["mano_obra_precio"] = _mobile_float(mano_precio_var.get(), 0.0)
            rec["mano_obra_iva_pct"] = _mobile_float(mano_iva_var.get(), 0.0)
            rec["repuestos"] = rows
        else:
            rec["items"] = rows
        totals = _mobile_recalcular_totales_record(rec, tipo)
        rec["mobile_valorizada"] = True
        rec["mobile_valorizacion_estado"] = "valorizada"
        rec["mobile_valorizada_at"] = _now()
        rec["mobile_valorizada_por"] = _actor(self)
        rec["mobile_constancia_sin_precios"] = True
        rec["mobile_pdf_constancia_sin_precios"] = True
        rec["updated_at"] = _now()
        rec["updated_by"] = _actor(self)
        _save_repo_collection(self, collection, data)
        pdf_valorizado_msg = ""
        try:
            # V25: al valorizar se genera un PDF paralelo valorizado, sin firma,
            # sin tocar la constancia firmada original.
            refreshed_item = dict(item)
            refreshed_item["target_id"] = rec.get("uid") if tipo == "orden" else rec.get("id")
            pdf_val_path = _mobile_generate_pdf_valorizado_record(self, refreshed_item, open_after=False)
            pdf_valorizado_msg = f"\nPDF valorizado: {pdf_val_path}"
        except Exception as pdf_exc:
            log_exception("APP_MOVIL", "MOBILE_VALORIZAR_PDF_VALORIZADO", pdf_exc)
            pdf_valorizado_msg = f"\nAviso: no se pudo generar el PDF valorizado: {pdf_exc}"
        try:
            _mobile_panel_refresh(self)
            _mobile_refresh_related_views(self)
        except Exception:
            pass
        messagebox.showinfo("Valorizar", f"Valorización guardada.\nTotal interno: ${_money(totals.get('total'))}{pdf_valorizado_msg}", parent=win)
        win.destroy()

    btns = ttk.Frame(win)
    btns.pack(fill="x", padx=10, pady=(0, 10))
    ttk.Button(btns, text="Editar precio ítem", command=_editar_precio).pack(side="left", padx=(0, 6))
    ttk.Button(btns, text="Poner ítem en cero", command=_poner_cero).pack(side="left", padx=(0, 6))
    ttk.Button(btns, text="Recalcular", command=_refresh_tree).pack(side="left", padx=(0, 6))
    ttk.Button(btns, text="Guardar valorización", command=_guardar).pack(side="left", padx=(16, 6))
    ttk.Button(btns, text="Cerrar", command=win.destroy).pack(side="right")
    _refresh_tree()

def _mobile_panel_integrar(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    tipo = "remito" if _txt(item.get("tipo")).lower() == "remito" else "orden"
    collection = item.get("coleccion")
    try:
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
        if bool(rec.get("mobile_integracion_finalizada")) and bool(rec.get("mobile_stock_aplicado")) and (bool(rec.get("mobile_ctacte_aplicado")) or not bool(rec.get("mobile_integracion_requiere_cc"))):
            messagebox.showinfo("App móvil", "Este documento móvil ya figura como integrado/finalizado.")
            return

        if not _mobile_record_valorizada(rec, tipo):
            if not messagebox.askyesno(
                "App móvil",
                "Este documento todavía no está valorizado.\n\n"
                "Puedo aplicar stock si los productos existen, pero para cuenta corriente primero hay que valorizar.\n\n"
                "¿Querés aplicar solo stock ahora?",
            ):
                return
            impactar_cc = False
        else:
            impactar_cc = messagebox.askyesno(
                "App móvil",
                "Se aplicará stock de los ítems que existan en Productos.\n\n"
                "¿También querés impactar este documento valorizado en cuenta corriente/resumen del cliente?",
            )

        # Cargar colecciones frescas relacionadas.
        _mobile_load_collection(self, "productos", {"_meta": {"next_id": 1}, "items": []})
        _mobile_load_collection(self, "stock_movimientos", {"_meta": {"next_id": 1}, "movs": []})
        _mobile_load_collection(self, "resumenes", {"_meta": {"next_item_id": 1, "next_stmt_num": 1}, "clientes": {}})

        stock_result = _mobile_apply_stock_for_record(self, rec, tipo)
        cc_result = {"applied": False, "warnings": []}
        if impactar_cc:
            cc_result = _mobile_apply_ctacte_for_record(self, rec, tipo)

        stock_ok = bool(rec.get("mobile_stock_aplicado")) or int((stock_result or {}).get("applied", 0) or 0) > 0
        cc_ok = (not impactar_cc) or bool((cc_result or {}).get("applied")) or bool(rec.get("mobile_ctacte_aplicado"))
        rec["mobile_revision_estado"] = "definitivo" if (stock_ok and cc_ok) else "pendiente_integracion"
        rec["mobile_integracion_finalizada"] = bool(stock_ok and cc_ok)
        rec["mobile_integracion_requiere_cc"] = bool(impactar_cc)
        rec["mobile_integracion_finalizada_at"] = _now() if rec["mobile_integracion_finalizada"] else _txt(rec.get("mobile_integracion_finalizada_at"))
        rec["mobile_integracion_finalizada_por"] = _actor(self) if rec["mobile_integracion_finalizada"] else _txt(rec.get("mobile_integracion_finalizada_por"))
        rec["mobile_integracion_stock"] = stock_result
        rec["mobile_integracion_ctacte"] = cc_result
        rec["updated_at"] = _now()
        rec["updated_by"] = _actor(self)
        setattr(self, collection, data)

        payloads = {
            collection: data,
            "stock_movimientos": getattr(self, "stock_movimientos", None),
            "resumenes": getattr(self, "resumenes", None),
        }
        payloads = {k: v for k, v in payloads.items() if isinstance(v, (dict, list))}
        _mobile_save_many(self, payloads)
        try:
            _mobile_generate_pdf_record(self, item, open_after=False)
        except Exception as pdf_exc:
            log_exception("APP_MOVIL", "MOBILE_INTEGRAR_PDF", pdf_exc)
        try:
            if _mobile_record_valorizada(rec, tipo):
                _mobile_generate_pdf_valorizado_record(self, item, open_after=False)
        except Exception as pdfv_exc:
            log_exception("APP_MOVIL", "MOBILE_INTEGRAR_PDF_VALORIZADO", pdfv_exc)
        try:
            _mobile_panel_refresh(self, silent=True)
            _mobile_refresh_related_views(self)
            for fn_name in ("_res_refresh_all", "_productos_refrescar", "_stock_movimientos_refrescar", "_pro13b_auto_refresh_mark_local_save"):
                fn = getattr(self, fn_name, None)
                if callable(fn):
                    try:
                        if fn_name == "_pro13b_auto_refresh_mark_local_save":
                            fn("app_movil_stock_cc")
                        else:
                            fn()
                    except Exception:
                        pass
        except Exception:
            pass
        msg = f"Documento móvil integrado.\nStock aplicado: {int((stock_result or {}).get('applied', 0) or 0)} movimiento(s)."
        if impactar_cc:
            msg += "\nCuenta corriente: " + ("aplicada" if (cc_result or {}).get("applied") else "no aplicada")
        if not rec.get("mobile_integracion_finalizada"):
            msg += "\n\nEl documento quedó pendiente de integración completa. Corregí los avisos y podés volver a aplicar."
        warnings = list((stock_result or {}).get("warnings") or []) + list((cc_result or {}).get("warnings") or [])
        if warnings:
            msg += "\n\nAvisos:\n- " + "\n- ".join(warnings[:10])
        messagebox.showinfo("App móvil", msg)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_INTEGRAR", exc)
        messagebox.showerror("App móvil", f"No se pudo integrar el documento móvil:\n{exc}")



def _mobile_is_definitivo(rec: dict[str, Any], tipo: str = "") -> bool:
    if bool(rec.get("mobile_documento_definitivo")):
        return True
    numero = _txt(rec.get("numero"))
    if not numero:
        return False
    up = numero.upper()
    # Los documentos que entran desde la app nacen con talonario móvil/provisorio.
    if up.startswith("OS-MOVIL") or up.startswith("REM-MOVIL") or up.startswith("APP-MOVIL"):
        return False
    return bool(rec.get("mobile_integracion_finalizada") or rec.get("facturado") or rec.get("ctacte_item_ids") or rec.get("mobile_ctacte_aplicado"))


def _mobile_documento_definitivo_label(rec: dict[str, Any], tipo: str = "") -> str:
    return "Sí" if _mobile_is_definitivo(rec, tipo) else "Pendiente"


def _mobile_facturacion_label(rec: dict[str, Any], tipo: str = "") -> str:
    if bool(rec.get("facturado")) or bool(rec.get("facturas_vinculadas")):
        return "Facturado"
    if bool(rec.get("mobile_facturacion_preparada")):
        return "Preparada"
    return "Pendiente"


def _mobile_numero_exists(data: dict[str, Any], numero: str, tipo: str, uid_actual: str = "", id_actual: int = 0) -> bool:
    numero_norm = _txt(numero).casefold()
    for row in list((data or {}).get("items") or []):
        if not isinstance(row, dict):
            continue
        if tipo == "orden" and uid_actual and _txt(row.get("uid")) == uid_actual:
            continue
        if tipo == "remito":
            try:
                if id_actual and int(row.get("id") or 0) == int(id_actual):
                    continue
            except Exception:
                pass
        if _txt(row.get("numero")).casefold() == numero_norm:
            return True
    return False


def _mobile_asignar_numero_definitivo(self, rec: dict[str, Any], tipo: str, data: dict[str, Any]) -> str:
    """Asigna número definitivo del talonario normal, conservando el número móvil original."""
    numero_actual = _txt(rec.get("numero"))
    if _mobile_is_definitivo(rec, tipo):
        return numero_actual
    rec.setdefault("mobile_numero_original", numero_actual or _txt(rec.get("mobile_numero_local")))
    meta = data.setdefault("_meta", {})
    if tipo == "orden":
        try:
            n = int(meta.get("next_num") or 1)
        except Exception:
            n = 1
        uid = _txt(rec.get("uid"))
        for _ in range(100000):
            numero = f"OS-{n:06d}"
            if not _mobile_numero_exists(data, numero, "orden", uid_actual=uid):
                meta["next_num"] = n + 1
                rec["numero"] = numero
                break
            n += 1
        else:
            raise RuntimeError("No se pudo asignar un número definitivo de orden.")
    else:
        try:
            n = int(meta.get("next_num") or 1)
        except Exception:
            n = 1
        try:
            rid = int(rec.get("id") or 0)
        except Exception:
            rid = 0
        for _ in range(100000):
            numero = f"R-{n:08d}"
            if not _mobile_numero_exists(data, numero, "remito", id_actual=rid):
                meta["next_num"] = n + 1
                rec["numero"] = numero
                rec["num"] = n
                break
            n += 1
        else:
            raise RuntimeError("No se pudo asignar un número definitivo de remito.")
    rec["mobile_documento_definitivo"] = True
    rec["mobile_documento_definitivo_at"] = _now()
    rec["mobile_documento_definitivo_por"] = _actor(self)
    rec["mobile_revision_estado"] = rec.get("mobile_revision_estado") or "definitivo"
    rec["updated_at"] = _now()
    rec["updated_by"] = _actor(self)
    return _txt(rec.get("numero"))


def _mobile_panel_convertir_definitivo(self, *, silent: bool = False) -> dict[str, Any] | None:
    item = _selected_doc(self)
    if not item:
        return None
    tipo = "remito" if _txt(item.get("tipo")).lower() == "remito" else "orden"
    collection = item.get("coleccion")
    try:
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
        anterior = _txt(rec.get("numero"))
        nuevo = _mobile_asignar_numero_definitivo(self, rec, tipo, data)
        if tipo == "remito":
            rec["estado"] = "CERRADO"
            rec["fecha_cierre"] = rec.get("fecha_cierre") or rec.get("fecha") or rec.get("fecha_apertura")
        else:
            rec.setdefault("estado_historial", [])
            if isinstance(rec.get("estado_historial"), list):
                rec["estado_historial"].append({"estado": rec.get("estado") or "Abierta", "fecha": _now(), "detalle": f"Numeración definitiva asignada desde panel móvil: {nuevo}"})
        _save_repo_collection(self, collection, data)
        try:
            # Regenera el PDF de constancia con el número definitivo, manteniendo sin precios visibles.
            refreshed = dict(item)
            refreshed["target_id"] = rec.get("uid") if tipo == "orden" else rec.get("id")
            _mobile_generate_pdf_record(self, refreshed, open_after=False)
        except Exception as pdf_exc:
            log_exception("APP_MOVIL", "MOBILE_DEFINITIVO_PDF", pdf_exc)
        try:
            _mobile_panel_refresh(self, silent=True)
            _mobile_refresh_related_views(self)
        except Exception:
            pass
        if not silent:
            messagebox.showinfo("App móvil", f"Documento convertido a definitivo.\n\nNúmero anterior: {anterior or '-'}\nNúmero definitivo: {nuevo}")
        return {"tipo": tipo, "collection": collection, "record": rec, "numero": nuevo, "data": data}
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_CONVERTIR_DEFINITIVO", exc)
        if not silent:
            messagebox.showerror("App móvil", f"No se pudo convertir a definitivo:\n{exc}")
        return None


def _mobile_current_doc_or_make_definitivo(self) -> tuple[str, str, dict[str, Any], dict[str, Any]] | None:
    item = _selected_doc(self)
    if not item:
        return None
    tipo = "remito" if _txt(item.get("tipo")).lower() == "remito" else "orden"
    collection = item.get("coleccion")
    data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
    if not _mobile_is_definitivo(rec, tipo):
        if not messagebox.askyesno("App móvil", "Este documento todavía tiene número móvil/provisorio.\n\n¿Querés asignarle ahora un número definitivo del sistema?"):
            return None
        # Reutiliza la selección actual, pero después vuelve a cargar el registro fresco.
        result = _mobile_panel_convertir_definitivo(self, silent=True)
        if not result:
            return None
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
    return tipo, collection, rec, data


def _mobile_factura_items_from_record(rec: dict[str, Any], tipo: str) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for row in _record_items(rec, "orden" if tipo == "orden" else "remito"):
        if not isinstance(row, dict):
            continue
        qty = abs(_mobile_item_qty(row))
        desc = _txt(row.get("descripcion"))
        codigo = _txt(row.get("codigo"))
        if qty <= 0 or not (desc or codigo):
            continue
        unit = _mobile_item_price(row)
        iva_pct = _mobile_item_iva(row)
        out.append({
            "codigo": codigo,
            "producto_id": (int(row.get("producto_id") or 0) or None),
            "desc": desc or codigo,
            "um": "07",
            "um_desc": _txt(row.get("unidad") or "UNIDAD") or "UNIDAD",
            "qty": qty,
            "unit": unit,
            "iva_pct": iva_pct,
            "origen_mobile": True,
        })
    if tipo == "orden":
        mano = _mobile_float(rec.get("mano_obra_precio"), 0.0)
        if mano > 0 or _txt(rec.get("detalle_mano_obra")):
            out.append({
                "codigo": "",
                "producto_id": None,
                "desc": "Servicio, mano de obra y viaje",
                "um": "07",
                "um_desc": "UNIDAD",
                "qty": 1.0,
                "unit": mano,
                "iva_pct": _mobile_float(rec.get("mano_obra_iva_pct"), 0.0),
                "origen_mobile": True,
            })
    if not out and _record_total(rec) > 0:
        out.append({
            "codigo": "",
            "producto_id": None,
            "desc": f"{'Orden de servicio' if tipo == 'orden' else 'Remito'} {_record_numero(rec)}",
            "um": "07",
            "um_desc": "UNIDAD",
            "qty": 1.0,
            "unit": _record_total(rec),
            "iva_pct": 0.0,
            "origen_mobile": True,
        })
    return out


def _mobile_panel_enviar_facturacion(self) -> None:
    """Carga el documento móvil valorizado en Facturación sin borrar ítems existentes."""
    try:
        current = _mobile_current_doc_or_make_definitivo(self)
        if not current:
            return
        tipo, collection, rec, data = current
        if not _mobile_record_valorizada(rec, tipo):
            messagebox.showwarning("App móvil", "Primero valorizá el documento móvil antes de enviarlo a Facturación.")
            return
        nuevos_items = _mobile_factura_items_from_record(rec, tipo)
        if not nuevos_items:
            messagebox.showwarning("App móvil", "No hay ítems valorizados válidos para cargar en Facturación.")
            return

        # Asegura que no se vuelva a descontar stock si ya fue aplicado desde el panel móvil.
        for it in nuevos_items:
            if tipo == "orden":
                it["origen_orden_servicio_uid"] = _txt(rec.get("uid"))
                it["origen_orden_servicio_numero"] = _txt(rec.get("numero"))
                it["stock_ya_impactado_por_orden_servicio"] = bool(rec.get("mobile_stock_aplicado"))
            else:
                try:
                    it["origen_remito_id"] = int(rec.get("id") or 0)
                except Exception:
                    it["origen_remito_id"] = 0
                it["origen_remito_numero"] = _txt(rec.get("numero"))
                it["stock_ya_impactado_por_remito"] = bool(rec.get("mobile_stock_aplicado"))

        cliente_ref = _record_cliente(rec, "remito" if tipo == "remito" else "orden")
        # Crear/abrir pestaña de facturación sin reiniciar lo que ya esté cargado.
        try:
            if tipo == "remito":
                from gv_core_remitos import _rem_asegurar_facturacion_sin_reiniciar
                _rem_asegurar_facturacion_sin_reiniciar(self)
            else:
                crear = getattr(self, "_crear_tab_facturacion", None)
                if callable(crear) and getattr(self, "fac_tab_emit", None) is None:
                    crear()
        except Exception:
            pass
        try:
            from gv_core_ordenes_servicio import _os_select_main_tab_by_text, _os_select_subtab_by_text
            _os_select_main_tab_by_text(self, "Facturación")
            _os_select_subtab_by_text(getattr(self, "fac_subnb", None), "Emisión")
        except Exception:
            pass

        current_items = list(getattr(self, "fac_items", []) or [])
        self.fac_items = current_items + nuevos_items
        try:
            if not current_items and hasattr(self, "fac_sel_var"):
                # Intentar seleccionar cliente real en el combo.
                try:
                    from gv_core_remitos import _rem_find_combo_value_for_cliente
                    self.fac_sel_var.set(_rem_find_combo_value_for_cliente(self, cliente_ref) or cliente_ref or "CONSUMIDOR FINAL")
                except Exception:
                    self.fac_sel_var.set(cliente_ref or "CONSUMIDOR FINAL")
            if hasattr(self, "_fac_on_cliente_selected"):
                self._fac_on_cliente_selected(None)
        except Exception:
            pass
        try:
            if hasattr(self, "fac_cond_venta_var"):
                self.fac_cond_venta_var.set("Cuenta corriente" if bool(rec.get("mobile_ctacte_aplicado")) else "Contado")
            if hasattr(self, "fac_impactar_ctacte_var"):
                # Si ya impactó la CC desde el panel, la factura no debe duplicar deuda.
                self.fac_impactar_ctacte_var.set(False if bool(rec.get("mobile_ctacte_aplicado")) else True)
            if hasattr(self, "fac_impactar_caja_var"):
                self.fac_impactar_caja_var.set(False)
            if hasattr(self, "fac_concepto_var"):
                has_service = tipo == "orden" or any(not _txt(x.get("codigo")) for x in nuevos_items)
                has_products = any(_txt(x.get("codigo")) for x in nuevos_items)
                self.fac_concepto_var.set("Productos y Servicios" if has_service and has_products else ("Servicios" if has_service else "Productos"))
            if hasattr(self, "_fac_on_concepto_changed"):
                self._fac_on_concepto_changed()
            if hasattr(self, "_fac_update_impacto_ui"):
                self._fac_update_impacto_ui()
        except Exception:
            pass
        try:
            self._fac_refresh_items()
        except Exception:
            pass

        # Vincular contexto de origen para que al emitir pueda marcar facturado y no duplicar.
        try:
            if tipo == "orden":
                from gv_core_ordenes_servicio import _os_factura_context_get, _os_factura_context_add_order, _os_factura_context_update_ui
                ctx = _os_factura_context_add_order(_os_factura_context_get(self), rec)
                self._fac_origen_orden_servicio_ctx = ctx
                _os_factura_context_update_ui(self)
            else:
                from gv_core_remitos import _rem_factura_context_get, _rem_factura_context_add_remito, _rem_update_factura_context_ui
                ctx = _rem_factura_context_add_remito(_rem_factura_context_get(self), rec)
                self._fac_origen_remito_ctx = ctx
                _rem_update_factura_context_ui(self)
        except Exception as ctx_exc:
            log_exception("APP_MOVIL", "MOBILE_FACTURACION_CTX", ctx_exc)

        rec["mobile_facturacion_preparada"] = True
        rec["mobile_facturacion_preparada_at"] = _now()
        rec["mobile_facturacion_preparada_por"] = _actor(self)
        rec["mobile_facturacion_items_count"] = len(nuevos_items)
        rec["updated_at"] = _now()
        rec["updated_by"] = _actor(self)
        _save_repo_collection(self, collection, data)
        try:
            _mobile_panel_refresh(self, silent=True)
            _mobile_refresh_related_views(self)
        except Exception:
            pass
        messagebox.showinfo(
            "App móvil",
            f"Documento móvil cargado en Facturación.\n\n"
            f"Tipo: {'Orden de servicio' if tipo == 'orden' else 'Remito'}\n"
            f"Número: {_record_numero(rec)}\n"
            f"Ítems agregados: {len(nuevos_items)}\n\n"
            "Los ítems se sumaron sin borrar lo que ya estuviera cargado. Revisá y emití la factura desde Facturación."
        )
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_ENVIAR_FACTURACION", exc)
        messagebox.showerror("App móvil", f"No se pudo enviar a Facturación:\n{exc}")

def _selected_doc(self) -> dict[str, Any] | None:
    tree = getattr(self, "mobile_docs_tree", None)
    idx_map = getattr(self, "mobile_docs_index", {}) or {}
    if tree is None:
        return None
    sel = tree.selection()
    if not sel:
        messagebox.showinfo("App móvil", "Seleccioná un documento móvil.")
        return None
    return idx_map.get(sel[0])



def _mobile_panel_group_iid(cliente: str) -> str:
    raw = _txt(cliente) or "SIN CLIENTE"
    digest = hashlib.md5(raw.encode("utf-8", errors="ignore")).hexdigest()[:12]
    safe = re.sub(r"[^A-Za-z0-9_]+", "_", raw)[:45].strip("_") or "cliente"
    return f"cli_{safe}_{digest}"


def _mobile_panel_capture_collapsed_clientes(self) -> set[str]:
    """Guarda estado abierto/cerrado de clientes en el panel móvil.

    V60: por defecto los clientes aparecen contraídos. Si el usuario abre uno,
    se recuerda como abierto; si lo cierra, se recuerda como contraído. El
    auto-refresco ya no puede volver a abrirlo solo.
    """
    tree = getattr(self, "mobile_docs_tree", None)
    closed = set(getattr(self, "_mobile_panel_collapsed_clientes", set()) or set())
    expanded = set(getattr(self, "_mobile_panel_expanded_clientes", set()) or set())
    if tree is None:
        return closed
    try:
        for iid in tree.get_children(""):
            try:
                tags = set(tree.item(iid, "tags") or [])
                if "mobile_grupo_cliente" not in tags:
                    continue
                cliente = _txt(tree.item(iid, "text")) or _txt((tree.item(iid, "values") or [""])[3])
                if not cliente:
                    continue
                if bool(tree.item(iid, "open")):
                    expanded.add(cliente)
                    closed.discard(cliente)
                else:
                    closed.add(cliente)
                    expanded.discard(cliente)
            except Exception:
                pass
    except Exception:
        pass
    try:
        setattr(self, "_mobile_panel_collapsed_clientes", closed)
        setattr(self, "_mobile_panel_expanded_clientes", expanded)
    except Exception:
        pass
    return closed

def _mobile_panel_rows_signature(rows: list[dict[str, Any]]) -> str:
    """Firma liviana para no reconstruir la tabla si nada cambió."""
    parts = []
    for item in rows or []:
        rec = item.get("record") or {}
        tipo = _txt(item.get("tipo"))
        parts.append((
            tipo,
            _txt(item.get("coleccion")),
            _txt(item.get("target_id")),
            _txt(rec.get("updated_at") or rec.get("actualizado_at") or rec.get("created_at") or rec.get("creado_at")),
            _txt(rec.get("numero") or rec.get("num") or rec.get("mobile_numero_local")),
            _record_cliente(rec, "remito" if tipo == "remito" else "orden"),
            _rev_state(rec),
            _txt(rec.get("estado")),
            bool(rec.get("mobile_valorizada")),
            _txt(rec.get("mobile_valorizacion_estado")),
            bool(rec.get("mobile_integracion_finalizada")),
            bool(rec.get("mobile_stock_aplicado")),
            bool(rec.get("mobile_ctacte_aplicado")),
            bool(rec.get("mobile_pdf_pending")),
            _txt(rec.get("pdf_path")),
            len(_record_items(rec, "orden" if tipo == "orden" else "remito")),
            _record_total(rec),
        ))
    return json.dumps(parts, ensure_ascii=False, default=str, separators=(",", ":"))


def _mobile_panel_cliente_filter_label(item: dict[str, Any]) -> str:
    return _mobile_cliente_nombre_for_item(item)


def _mobile_panel_update_cliente_options(self, rows: list[dict[str, Any]]) -> None:
    combo = getattr(self, "mobile_cliente_combo", None)
    if combo is None:
        return
    try:
        search = _txt(getattr(self, "mobile_cliente_search_var", tk.StringVar(value="")).get()).lower()
    except Exception:
        search = ""
    selected = "Todos"
    try:
        selected = _txt(self.mobile_cliente_var.get()) or "Todos"
    except Exception:
        pass
    nombres = sorted({ _mobile_panel_cliente_filter_label(r) for r in rows if _mobile_panel_cliente_filter_label(r) }, key=lambda x: x.lower())
    if search:
        nombres = [n for n in nombres if search in n.lower()]
    values = ["Todos"] + nombres
    try:
        combo.configure(values=values)
        if selected not in values:
            self.mobile_cliente_var.set("Todos")
    except Exception:
        pass


def _mobile_panel_cliente_filter_apply(self, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    try:
        selected = _txt(self.mobile_cliente_var.get())
    except Exception:
        selected = ""
    if not selected or selected == "Todos":
        return rows
    selected_l = selected.lower()
    return [r for r in rows if _mobile_panel_cliente_filter_label(r).lower() == selected_l]

def _mobile_panel_refresh(self, silent: bool = False, *, force: bool = True, refresh_inbox: bool | None = None) -> None:
    try:
        if not bool(getattr(self, "_mobile_panel_polling_started", False)):
            _mobile_panel_start_polling(self)
    except Exception:
        pass
    tree = getattr(self, "mobile_docs_tree", None)
    if tree is None:
        return
    selected_key = ""
    try:
        old_map = getattr(self, "mobile_docs_index", {}) or {}
        sel = list(tree.selection() or [])
        if sel and sel[0] in old_map:
            old_item = old_map.get(sel[0]) or {}
            selected_key = f"{old_item.get('tipo')}|{old_item.get('coleccion')}|{old_item.get('target_id')}"
    except Exception:
        selected_key = ""
    closed_clientes = _mobile_panel_capture_collapsed_clientes(self)
    rows = []
    rows_unfiltered = []
    try:
        rows_unfiltered = _collect_mobile_docs(self)
        filtro_tipo = _txt(getattr(self, "_mobile_panel_filter_tipo", "")).lower()
        rows = rows_unfiltered
        if filtro_tipo:
            rows = [r for r in rows if _txt(r.get("tipo")).lower() == filtro_tipo]
        rows = _mobile_panel_date_filter_apply(self, rows)
        try:
            setattr(self, "_mobile_panel_last_rows_unfiltered", rows)
        except Exception:
            pass
        _mobile_panel_update_cliente_options(self, rows)
        rows = _mobile_panel_cliente_filter_apply(self, rows)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PANEL_REFRESH", exc)
        try:
            self.mobile_status_var.set(f"Error al cargar documentos móviles: {exc}")
        except Exception:
            pass
        return

    try:
        sig = _mobile_panel_rows_signature(rows)
        old_sig = _txt(getattr(self, "_mobile_panel_last_rows_signature", ""))
        if not force and sig == old_sig:
            setattr(self, "_mobile_panel_last_refresh_ts", time.time())
            return
        setattr(self, "_mobile_panel_last_rows_signature", sig)
    except Exception:
        pass

    try:
        for iid in tree.get_children(""):
            tree.delete(iid)
    except Exception:
        pass
    self.mobile_docs_index = {}

    pendientes = 0
    revisados = 0
    group_by_cliente = bool(getattr(self, "_mobile_panel_group_by_cliente", False))
    default_collapsed = bool(getattr(self, "_mobile_panel_default_collapsed_clientes", True))
    expanded_clientes = set(getattr(self, "_mobile_panel_expanded_clientes", set()) or set())
    groups: dict[str, str] = {}
    for pos, item in enumerate(rows):
        rec = item.get("record") or {}
        tipo = item.get("tipo") or ""
        estado_rev = _rev_state(rec).lower()
        if estado_rev in {"revisado", "aprobado"}:
            revisados += 1
        else:
            pendientes += 1
        pdf_status = "Pendiente" if bool(rec.get("mobile_pdf_pending")) else ("Sí" if _txt(rec.get("pdf_path")) else "No")
        firma = "Sí" if _txt(rec.get("mobile_firma_base64") or rec.get("firma_base64")) else "No"
        iid = f"mob_{pos}"
        valorizacion = _mobile_record_valorizacion_label(rec, tipo)
        total_display = _money(_record_total(rec)) if _mobile_record_valorizada(rec, tipo) else "Pendiente"
        cliente = _record_cliente(rec, "remito" if tipo == "remito" else "orden")
        values = (
            "Orden" if tipo == "orden" else "Remito",
            _record_numero(rec),
            _record_fecha(rec),
            cliente,
            total_display,
            valorizacion,
            _mobile_documento_definitivo_label(rec, tipo),
            _mobile_facturacion_label(rec, tipo),
            _txt(rec.get("estado") or "-"),
            _rev_state(rec),
            pdf_status,
            firma,
            str(len(rec.get("adjuntos") or [])),
            _txt(rec.get("mobile_device_id")),
        )
        parent = ""
        if group_by_cliente:
            cliente_key = cliente or "SIN CLIENTE"
            parent = groups.get(cliente_key, "")
            if not parent:
                parent = _mobile_panel_group_iid(cliente_key)
                groups[cliente_key] = parent
                try:
                    is_open = (cliente_key in expanded_clientes) if default_collapsed else (cliente_key not in closed_clientes)
                    if cliente_key in closed_clientes:
                        is_open = False
                    tree.insert(
                        "", "end", iid=parent, text=cliente_key,
                        open=is_open,
                        values=("", "", "", cliente_key, "", "", "", "", "", "", "", "", "", ""),
                        tags=("mobile_grupo_cliente",)
                    )
                except Exception:
                    parent = ""
        row_tag = _mobile_record_row_tag(rec, tipo)
        try:
            tree.insert(parent, "end", iid=iid, text="", values=values, tags=(row_tag,))
        except Exception:
            tree.insert(parent, "end", values=values, tags=(row_tag,))
            try:
                iid = tree.get_children(parent)[-1]
            except Exception:
                iid = tree.get_children("")[-1]
        self.mobile_docs_index[iid] = item
        try:
            this_key = f"{item.get('tipo')}|{item.get('coleccion')}|{item.get('target_id')}"
            if selected_key and this_key == selected_key:
                tree.selection_set(iid)
                tree.focus(iid)
                # Solo hace scroll automático si el padre está abierto; así no
                # vuelve a desplegar clientes contraídos por el usuario.
                try:
                    parent_iid = tree.parent(iid)
                    if not parent_iid or bool(tree.item(parent_iid, "open")):
                        tree.see(iid)
                except Exception:
                    pass
        except Exception:
            pass

    try:
        self.mobile_status_var.set(f"Órdenes recibidas desde app: {len(rows)} | pendientes: {pendientes} | revisadas: {revisados}{_mobile_panel_date_filter_label(self)} | clientes contraídos por defecto | auto-refresco liviano activo")
    except Exception:
        pass
    try:
        setattr(self, "_mobile_panel_last_refresh_ts", time.time())
    except Exception:
        pass
    try:
        if refresh_inbox is None:
            refresh_inbox = bool(force)
        if refresh_inbox:
            _mobile_panel_refresh_inbox(self)
    except Exception:
        pass


def _mobile_panel_mark(self, estado: str) -> None:
    item = _selected_doc(self)
    if not item:
        return
    try:
        collection = item.get("coleccion")
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
        rec["mobile_revision_estado"] = estado
        rec["mobile_revisado_at"] = _now() if estado == "revisado" else ""
        rec["mobile_revisado_por"] = _actor(self) if estado == "revisado" else ""
        rec["updated_at"] = _now()
        rec["updated_by"] = _actor(self)
        _save_repo_collection(self, collection, data)
        _mobile_panel_refresh(self)
        messagebox.showinfo("App móvil", f"Documento marcado como {estado}.")
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PANEL_MARK", exc)
        messagebox.showerror("App móvil", f"No se pudo actualizar el documento:\n{exc}")


def _mobile_panel_pdf_pending(self, pending: bool = True) -> None:
    item = _selected_doc(self)
    if not item:
        return
    try:
        collection = item.get("coleccion")
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
        rec["mobile_pdf_pending"] = bool(pending)
        rec["updated_at"] = _now()
        rec["updated_by"] = _actor(self)
        _save_repo_collection(self, collection, data)
        _mobile_panel_refresh(self)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PANEL_PDF_PENDING", exc)
        messagebox.showerror("App móvil", f"No se pudo actualizar estado PDF:\n{exc}")


def _mobile_panel_load_orden_to_form(self) -> None:
    """Carga una orden recibida desde la app en el formulario normal de Nueva orden.

    No crea una pestaña separada ni convierte nada por fuera del flujo de PC:
    el usuario revisa/carga precios y guarda con la misma lógica de las órdenes
    normales. El PDF firmado de campo queda preservado como constancia móvil.
    """
    item = _selected_doc(self)
    if not item:
        return
    if _txt(item.get("tipo")).lower() != "orden":
        messagebox.showinfo("Órdenes móviles", "Esta acción aplica solo a órdenes de servicio.")
        return
    try:
        collection = item.get("coleccion")
        data, items, idx, rec = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
        rec = copy.deepcopy(rec if isinstance(rec, dict) else (item.get("record") or {}))
        if rec.get("pdf_path") and not rec.get("mobile_pdf_constancia_path") and bool(rec.get("origen_mobile")):
            rec["mobile_pdf_constancia_path"] = rec.get("pdf_path")
        loader = getattr(self, "_os_load_record_into_form", None)
        if not callable(loader):
            try:
                from gv_core_ordenes_servicio import _os_load_record_into_form
                loader = lambda r: _os_load_record_into_form(self, r)
            except Exception:
                loader = None
        if not callable(loader):
            messagebox.showwarning("Órdenes móviles", "No está disponible el formulario de Órdenes de servicio.")
            return
        loader(rec)
        try:
            if hasattr(self, "notebook") and hasattr(self, "os_tab_frame"):
                self.notebook.select(self.os_tab_frame)
            if hasattr(self, "os_nb") and hasattr(self, "os_tab_nueva"):
                self.os_nb.select(self.os_tab_nueva)
        except Exception:
            pass
        try:
            rec["mobile_abierta_en_form_pc_at"] = _now()
            rec["mobile_abierta_en_form_pc_por"] = _actor(self)
            # Persistimos solo el estado de apertura si el registro real existe.
            data2, items2, idx2, real = _find_repo_record(self, collection, _txt(item.get("target_id")), item.get("index"))
            if isinstance(real, dict):
                real["mobile_abierta_en_form_pc_at"] = rec["mobile_abierta_en_form_pc_at"]
                real["mobile_abierta_en_form_pc_por"] = rec["mobile_abierta_en_form_pc_por"]
                _save_repo_collection(self, collection, data2)
        except Exception:
            pass
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_LOAD_ORDEN_TO_FORM", exc)
        messagebox.showerror("Órdenes móviles", f"No se pudo cargar la orden en el formulario:\n{exc}")


def _mobile_panel_open_module(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    tipo = item.get("tipo")
    wanted = "Órdenes" if tipo == "orden" else "Remitos"
    nb = getattr(self, "notebook", None)
    if nb is None:
        return
    try:
        rec = item.get("record") or {}
        numero = _record_numero(rec)
        target_uid = _txt(rec.get("uid") or rec.get("id") or item.get("target_id"))
        for tab_id in nb.tabs():
            label = _txt(nb.tab(tab_id, "text"))
            if wanted.lower() in label.lower():
                nb.select(tab_id)
                if tipo == "orden":
                    # Limpia filtros para que la orden pueda verse, refresca historial y selecciona/carga la orden.
                    try:
                        if hasattr(self, "os_hist_buscar_var"):
                            self.os_hist_buscar_var.set("")
                        if hasattr(self, "os_hist_cliente_var"):
                            self.os_hist_cliente_var.set("")
                        if hasattr(self, "os_hist_estado_var"):
                            self.os_hist_estado_var.set("Todos")
                        if hasattr(self, "os_hist_facturacion_var"):
                            self.os_hist_facturacion_var.set("Todos")
                    except Exception:
                        pass
                    refresher = getattr(self, "_os_hist_refresh", None)
                    if callable(refresher):
                        try:
                            refresher()
                        except Exception:
                            pass
                    tv = getattr(self, "os_hist_tree", None)
                    if tv is not None:
                        found_iid = ""
                        try:
                            mapping = getattr(self, "os_hist_uid_map", {}) or {}
                            for iid, row in mapping.items():
                                if _txt(row.get("uid")) == target_uid or _txt(row.get("numero")) == numero:
                                    found_iid = iid
                                    break
                            if not found_iid:
                                for iid in tv.get_children():
                                    vals = [str(x) for x in (tv.item(iid, "values") or [])]
                                    if numero and any(numero == v for v in vals):
                                        found_iid = iid
                                        break
                            if found_iid:
                                tv.selection_set(found_iid)
                                tv.focus(found_iid)
                                tv.see(found_iid)
                                onsel = getattr(self, "_os_hist_on_select", None)
                                if callable(onsel):
                                    try:
                                        onsel()
                                    except Exception:
                                        pass
                                loader = getattr(self, "_os_hist_load_selected_to_form", None)
                                if callable(loader):
                                    try:
                                        loader()
                                    except Exception:
                                        pass
                            else:
                                messagebox.showinfo("App móvil", "Abrí el módulo de Órdenes, pero no pude seleccionar esa orden en el historial.")
                        except Exception as exc:
                            messagebox.showwarning("App móvil", f"Abrí Órdenes, pero no pude seleccionar/cargar la orden:\n{exc}")
                    return
                else:
                    try:
                        if hasattr(self, "rem_hist_buscar_var"):
                            self.rem_hist_buscar_var.set("")
                        self.rem_hist_sel_token = None
                    except Exception:
                        pass
                    refresher = getattr(self, "_rem_hist_refrescar", None)
                    if callable(refresher):
                        try:
                            refresher(force=True)
                        except TypeError:
                            refresher()
                        except Exception:
                            pass
                    # Selección básica por número/id si la tabla existe.
                    tv = getattr(self, "rem_hist_tree", None)
                    if tv is not None:
                        try:
                            for iid in tv.get_children():
                                vals = [str(x) for x in (tv.item(iid, "values") or [])]
                                if numero and any(numero == v for v in vals):
                                    tv.selection_set(iid)
                                    tv.focus(iid)
                                    tv.see(iid)
                                    break
                        except Exception:
                            pass
                    return
        messagebox.showinfo("App móvil", f"No encontré la pestaña de {wanted}.")
    except Exception as exc:
        messagebox.showwarning("App móvil", f"No pude abrir el módulo correspondiente:\n{exc}")


def _mobile_panel_detail(self) -> None:
    item = _selected_doc(self)
    if not item:
        return
    rec = item.get("record") or {}
    tipo = item.get("tipo") or ""
    win = tk.Toplevel(self)
    win.title("Detalle documento móvil")
    try:
        win.geometry("980x680")
        win.minsize(760, 480)
    except Exception:
        pass
    try:
        win.transient(self)
    except Exception:
        pass

    top = ttk.Frame(win)
    top.pack(fill="x", padx=10, pady=10)
    info = [
        ("Tipo", "Orden de servicio" if tipo == "orden" else "Remito"),
        ("Número", _record_numero(rec)),
        ("Fecha", _record_fecha(rec)),
        ("Cliente", _record_cliente(rec, "remito" if tipo == "remito" else "orden")),
        ("Total interno", _money(_record_total(rec)) if _mobile_record_valorizada(rec, tipo) else "Pendiente de valorizar"),
        ("Valorización", _mobile_record_valorizacion_label(rec, tipo)),
        ("Definitivo", _mobile_documento_definitivo_label(rec, tipo)),
        ("Facturación", _mobile_facturacion_label(rec, tipo)),
        ("Estado", _txt(rec.get("estado") or "-")),
        ("Revisión", _rev_state(rec)),
        ("Dispositivo", _txt(rec.get("mobile_device_id"))),
        ("ID móvil", _txt(rec.get("mobile_entity_id"))),
        ("Firma", "Sí" if _txt(rec.get("mobile_firma_base64") or rec.get("firma_base64")) else "No"),
        ("Adjuntos", str(len(rec.get("adjuntos") or []))),
    ]
    for i, (k, v) in enumerate(info):
        ttk.Label(top, text=f"{k}:", font=("Segoe UI", 9, "bold")).grid(row=i // 2, column=(i % 2) * 2, sticky="w", padx=(0, 4), pady=2)
        ttk.Label(top, text=v or "-").grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="w", padx=(0, 20), pady=2)

    box = ttk.LabelFrame(win, text="Ítems")
    box.pack(fill="both", expand=False, padx=10, pady=(0, 8))
    cols = ("codigo", "descripcion", "cantidad", "precio", "iva", "total")
    tree = ttk.Treeview(box, columns=cols, show="headings", height=7)
    for col, title, width in [
        ("codigo", "Código", 110),
        ("descripcion", "Descripción", 360),
        ("cantidad", "Cant.", 80),
        ("precio", "Precio", 100),
        ("iva", "IVA %", 70),
        ("total", "Total", 110),
    ]:
        tree.heading(col, text=title)
        tree.column(col, width=width, anchor="w")
    vsb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")
    for row in _record_items(rec, "orden" if tipo == "orden" else "remito"):
        tree.insert("", "end", values=(
            _txt(row.get("codigo")),
            _txt(row.get("descripcion")),
            _txt(row.get("cantidad")),
            _money(row.get("precio_unitario") or row.get("precio_unit") or row.get("precio")),
            _txt(row.get("iva_pct") or row.get("iva")),
            _money(row.get("total")),
        ))

    raw_box = ttk.LabelFrame(win, text="Datos completos / trazabilidad")
    raw_box.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    text = ScrolledText(raw_box, wrap="word", height=12)
    text.pack(fill="both", expand=True)
    try:
        text.insert("1.0", json.dumps(rec, ensure_ascii=False, indent=2, default=str))
    except Exception:
        text.insert("1.0", str(rec))
    text.configure(state="disabled")

    actions = ttk.Frame(win)
    actions.pack(fill="x", padx=10, pady=(0, 10))
    ttk.Button(actions, text="Abrir PDF firmado", command=lambda: _mobile_panel_open_pdf(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="PDF valorizado", command=lambda: _mobile_panel_open_pdf_valorizado(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Ver firma", command=lambda: _mobile_panel_show_signature(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Abrir adjuntos", command=lambda: _mobile_panel_open_adjuntos(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Valorizar", command=lambda: _mobile_panel_valorizar(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Aplicar stock/CC", command=lambda: _mobile_panel_integrar(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Convertir definitivo (provisorio viejo)", command=lambda: _mobile_panel_convertir_definitivo(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Enviar a Facturación", command=lambda: _mobile_panel_enviar_facturacion(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Marcar revisado", command=lambda: (_mobile_panel_mark(self, "revisado"), win.destroy())).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Volver a pendiente", command=lambda: (_mobile_panel_mark(self, "pendiente"), win.destroy())).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Cerrar", command=win.destroy).pack(side="right")


def _mobile_panel_refresh_inbox(self) -> None:
    tree = getattr(self, "mobile_inbox_tree", None)
    if tree is None:
        return
    for iid in tree.get_children():
        tree.delete(iid)
    rows = []
    error = ""
    try:
        backend = getattr(self, "data_backend", None)
        if backend is None or str(getattr(backend, "mode", "") or "").lower() != "postgres":
            raise RuntimeError("Backend no está en modo PostgreSQL")
        backend.ensure_runtime()
        repo = backend.repositories.get("clientes")
        conn = repo._connect()
        try:
            cur = conn.cursor()
            try:
                cur.execute(
                    """
                    SELECT id, device_id, queue_id, entity_type, entity_id, action,
                           received_at::text, processed_at::text, process_status, coalesce(process_error,'')
                    FROM mobile_sync_inbox
                    ORDER BY id DESC
                    LIMIT 80
                    """
                )
                rows = list(cur.fetchall() or [])
            finally:
                try:
                    cur.close()
                except Exception:
                    pass
        finally:
            try:
                conn.close()
            except Exception:
                pass
    except Exception as exc:
        error = str(exc)

    if error:
        try:
            tree.insert("", "end", values=("-", "-", "-", "-", "-", "-", "Sin trazabilidad", error[:180]))
        except Exception:
            pass
        return
    for row in rows:
        try:
            tree.insert("", "end", values=(row[0], row[1], row[2], row[3], row[4], row[5], row[8], row[9]))
        except Exception:
            pass


def _mobile_panel_context_menu(self):
    menu = getattr(self, "mobile_docs_context_menu", None)
    if menu is None:
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Cargar en Nueva orden para valorizar", command=lambda: _mobile_panel_load_orden_to_form(self))
        menu.add_command(label="Ver detalle", command=lambda: _mobile_panel_detail(self))
        menu.add_separator()
        menu.add_command(label="Abrir PDF firmado / constancia", command=lambda: _mobile_panel_open_pdf(self))
        menu.add_command(label="Generar PDF firmado / constancia", command=lambda: _mobile_panel_generate_pdf(self, True))
        menu.add_command(label="Abrir PDF valorizado", command=lambda: _mobile_panel_open_pdf_valorizado(self))
        menu.add_command(label="Generar PDF valorizado", command=lambda: _mobile_panel_generate_pdf_valorizado(self, True))
        menu.add_command(label="Ver firma", command=lambda: _mobile_panel_show_signature(self))
        menu.add_command(label="Abrir adjuntos", command=lambda: _mobile_panel_open_adjuntos(self))
        menu.add_separator()
        menu.add_command(label="Valorizar", command=lambda: _mobile_panel_valorizar(self))
        menu.add_command(label="Aplicar stock/CC", command=lambda: _mobile_panel_integrar(self))
        menu.add_command(label="Convertir definitivo (solo provisorios viejos)", command=lambda: _mobile_panel_convertir_definitivo(self))
        menu.add_command(label="Enviar a Facturación", command=lambda: _mobile_panel_enviar_facturacion(self))
        menu.add_separator()
        menu.add_command(label="Marcar revisado", command=lambda: _mobile_panel_mark(self, "revisado"))
        menu.add_command(label="Volver a pendiente", command=lambda: _mobile_panel_mark(self, "pendiente"))
        menu.add_command(label="Marcar PDF pendiente", command=lambda: _mobile_panel_pdf_pending(self, True))
        menu.add_separator()
        menu.add_command(label="Abrir módulo", command=lambda: _mobile_panel_open_module(self))
        self.mobile_docs_context_menu = menu
    return menu


def _mobile_panel_show_context_menu(self, event=None) -> str:
    tree = getattr(self, "mobile_docs_tree", None)
    if tree is None:
        return "break"
    try:
        iid = tree.identify_row(getattr(event, "y", 0)) if event is not None else ""
        if iid:
            tree.selection_set(iid)
            tree.focus(iid)
            tree.see(iid)
        elif not tree.selection():
            return "break"
        try:
            sel_iid = (tree.selection() or [""])[0]
            if sel_iid not in (getattr(self, "mobile_docs_index", {}) or {}):
                return "break"
        except Exception:
            pass
        menu = _mobile_panel_context_menu(self)
        if event is not None:
            menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()  # type: ignore[name-defined]
        except Exception:
            pass
    return "break"


def _crear_tab_mobile(self) -> None:
    """Integra los documentos de la app dentro de Órdenes de servicio.

    V27: ya no crea una pestaña superior "Móvil". La recepción queda como
    subpestaña de Órdenes de servicio para que el flujo real sea:
    sincronizar campo -> abrir Órdenes -> cargar en Nueva orden -> valorizar/guardar.
    """
    if getattr(self, "_tab_mobile_panel_created", False):
        return
    nb = getattr(self, "os_nb", None)
    if nb is None:
        try:
            self.after(800, lambda app=self: _crear_tab_mobile(app))
        except Exception:
            pass
        return

    frame = ttk.Frame(nb)
    self._tab_mobile = frame
    self._tab_mobile_panel_created = True
    self._mobile_panel_filter_tipo = "orden"
    self._mobile_panel_group_by_cliente = True
    self._mobile_panel_default_collapsed_clientes = True
    self._mobile_panel_collapsed_clientes = set()
    self._mobile_panel_expanded_clientes = set()
    try:
        nb.add(frame, text="Recibidas desde app")
    except Exception:
        return

    self.mobile_status_var = tk.StringVar(value="Órdenes recibidas desde la app móvil listas para revisar.")
    header = ttk.LabelFrame(frame, text="Órdenes de servicio recibidas desde celular/tablet")
    header.pack(fill="x", padx=10, pady=8)
    ttk.Label(
        header,
        text="Al volver del campo, sincronizá la app. Hacé doble clic en una orden para cargarla en Nueva orden, completar precios y guardar con la lógica normal del programa.",
        anchor="w",
    ).pack(fill="x", padx=8, pady=(6, 2))
    ttk.Label(header, textvariable=self.mobile_status_var, anchor="w").pack(fill="x", padx=8, pady=(0, 2))
    ttk.Label(
        header,
        text="Colores: naranja = falta valorizar/guardar en oficina o impactar CC; verde = ya cargada, valorizada y aplicada a cuenta corriente.",
        anchor="w",
        foreground="#566573",
    ).pack(fill="x", padx=8, pady=(0, 6))

    actions = ttk.Frame(frame)
    actions.pack(fill="x", padx=10, pady=(0, 8))
    ttk.Button(actions, text="Refrescar ahora", command=lambda: _mobile_panel_refresh(self)).pack(side="left", padx=(0, 6))
    self.mobile_cliente_search_var = tk.StringVar(value="")
    self.mobile_cliente_var = tk.StringVar(value="Todos")
    ttk.Label(actions, text="Buscar cliente:").pack(side="left", padx=(10, 4))
    ent_cli = ttk.Entry(actions, textvariable=self.mobile_cliente_search_var, width=24)
    ent_cli.pack(side="left", padx=(0, 6))
    ttk.Label(actions, text="Cliente:").pack(side="left", padx=(6, 4))
    self.mobile_cliente_combo = ttk.Combobox(actions, textvariable=self.mobile_cliente_var, values=["Todos"], state="readonly", width=34)
    self.mobile_cliente_combo.pack(side="left", padx=(0, 8))
    try:
        self.mobile_cliente_search_var.trace_add("write", lambda *_: (_mobile_panel_update_cliente_options(self, getattr(self, "_mobile_panel_last_rows_unfiltered", [])), None))
        self.mobile_cliente_combo.bind("<<ComboboxSelected>>", lambda _e: _mobile_panel_refresh(self))
    except Exception:
        pass
    ttk.Label(actions, text="Doble clic: cargar en Nueva orden. Clic derecho: acciones adicionales.", foreground="#566573").pack(side="left", padx=(8, 0))

    filtros = ttk.Frame(frame)
    filtros.pack(fill="x", padx=10, pady=(0, 8))
    self.mobile_fecha_desde_var = tk.StringVar(value="")
    self.mobile_fecha_hasta_var = tk.StringVar(value="")
    ttk.Label(filtros, text="Fecha desde:").pack(side="left", padx=(0, 4))
    ent_desde = ttk.Entry(filtros, textvariable=self.mobile_fecha_desde_var, width=12)
    ent_desde.pack(side="left", padx=(0, 2))
    ttk.Button(filtros, text="Calendario", command=lambda: _mobile_show_calendar_popup(self, self.mobile_fecha_desde_var, "Fecha desde")).pack(side="left", padx=(0, 8))
    ttk.Label(filtros, text="hasta:").pack(side="left", padx=(0, 4))
    ent_hasta = ttk.Entry(filtros, textvariable=self.mobile_fecha_hasta_var, width=12)
    ent_hasta.pack(side="left", padx=(0, 2))
    ttk.Button(filtros, text="Calendario", command=lambda: _mobile_show_calendar_popup(self, self.mobile_fecha_hasta_var, "Fecha hasta")).pack(side="left", padx=(0, 8))
    ttk.Button(filtros, text="Aplicar fechas", command=lambda: _mobile_panel_refresh(self)).pack(side="left", padx=(0, 6))
    ttk.Button(filtros, text="Limpiar fechas", command=lambda: _mobile_panel_clear_date_filter(self)).pack(side="left", padx=(0, 8))
    ttk.Label(filtros, text="Formato: dd/mm/aaaa. Los clientes aparecen minimizados por defecto.", foreground="#566573").pack(side="left", padx=(8, 0))
    try:
        ent_desde.bind("<Return>", lambda _e: _mobile_panel_refresh(self))
        ent_hasta.bind("<Return>", lambda _e: _mobile_panel_refresh(self))
    except Exception:
        pass

    docs_box = ttk.LabelFrame(frame, text="Órdenes recibidas desde app para el cliente seleccionado")
    docs_box.pack(fill="both", expand=True, padx=10, pady=(0, 8))
    cols = ("tipo", "numero", "fecha", "cliente", "total", "valorizacion", "definitivo", "facturacion", "estado", "revision", "pdf", "firma", "adjuntos", "device")
    tree = ttk.Treeview(docs_box, columns=cols, show="tree headings", height=14)
    tree.heading("#0", text="Cliente")
    tree.column("#0", width=260, anchor="w")
    headings = [
        ("tipo", "Tipo", 75),
        ("numero", "Número", 115),
        ("fecha", "Fecha", 95),
        ("cliente", "Cliente", 220),
        ("total", "Total interno", 105),
        ("valorizacion", "Valorización", 115),
        ("definitivo", "Definitivo", 95),
        ("facturacion", "Facturación", 105),
        ("estado", "Estado", 105),
        ("revision", "Revisión", 100),
        ("pdf", "PDF", 80),
        ("firma", "Firma", 70),
        ("adjuntos", "Adj.", 60),
        ("device", "Dispositivo", 165),
    ]
    for col, title, width in headings:
        tree.heading(col, text=title)
        tree.column(col, width=width, anchor="w")
    vsb = ttk.Scrollbar(docs_box, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(docs_box, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    docs_box.grid_rowconfigure(0, weight=1)
    docs_box.grid_columnconfigure(0, weight=1)
    self.mobile_docs_tree = tree
    self.mobile_docs_index = {}
    try:
        tree.tag_configure("mobile_pendiente_oficina", background="#F5A623", foreground="#111111")
        tree.tag_configure("mobile_ok_oficina", background="#A9DFBF", foreground="#111111")
        tree.tag_configure("mobile_grupo_cliente", background="#EAECEE", foreground="#111111")
    except Exception:
        pass
    try:
        tree.bind("<Double-1>", lambda _e: _mobile_panel_load_orden_to_form(self))
        tree.bind("<Return>", lambda _e: _mobile_panel_load_orden_to_form(self))
        tree.bind("<Button-3>", lambda e: _mobile_panel_show_context_menu(self, e))
        tree.bind("<Button-2>", lambda e: _mobile_panel_show_context_menu(self, e))
        tree.bind("<<TreeviewOpen>>", lambda _e: _mobile_panel_capture_collapsed_clientes(self), add="+")
        tree.bind("<<TreeviewClose>>", lambda _e: _mobile_panel_capture_collapsed_clientes(self), add="+")
    except Exception:
        pass

    try:
        self.after(450, lambda: _mobile_panel_refresh(self))
    except Exception:
        _mobile_panel_refresh(self)
    try:
        _mobile_panel_start_polling(self)
    except Exception as exc:
        log_exception("APP_MOVIL", "MOBILE_PANEL_START_POLLING", exc)


def bind_mobile_panel_methods(app_cls) -> None:
    if getattr(app_cls, "_mobile_panel_methods_bound_v60", False):
        return

    app_cls._crear_tab_mobile = _crear_tab_mobile
    app_cls._mobile_panel_refresh = _mobile_panel_refresh
    app_cls._mobile_panel_detail = _mobile_panel_detail
    app_cls._mobile_panel_mark_reviewed = lambda self: _mobile_panel_mark(self, "revisado")
    app_cls._mobile_panel_mark_pending = lambda self: _mobile_panel_mark(self, "pendiente")
    app_cls._mobile_panel_pdf_pending = lambda self: _mobile_panel_pdf_pending(self, True)
    app_cls._mobile_panel_generate_pdf = _mobile_panel_generate_pdf
    app_cls._mobile_panel_open_pdf = _mobile_panel_open_pdf
    app_cls._mobile_panel_show_signature = _mobile_panel_show_signature
    app_cls._mobile_panel_open_adjuntos = _mobile_panel_open_adjuntos
    app_cls._mobile_panel_generate_pdf_valorizado = _mobile_panel_generate_pdf_valorizado
    app_cls._mobile_panel_open_pdf_valorizado = _mobile_panel_open_pdf_valorizado
    app_cls._mobile_panel_load_orden_to_form = _mobile_panel_load_orden_to_form
    app_cls._mobile_panel_show_context_menu = _mobile_panel_show_context_menu
    app_cls._mobile_panel_integrar = _mobile_panel_integrar
    app_cls._mobile_panel_valorizar = _mobile_panel_valorizar
    app_cls._mobile_panel_convertir_definitivo = _mobile_panel_convertir_definitivo
    app_cls._mobile_panel_enviar_facturacion = _mobile_panel_enviar_facturacion
    app_cls._mobile_panel_start_polling = _mobile_panel_start_polling
    app_cls._mobile_panel_poll_tick = _mobile_panel_poll_tick

    old_cli_eliminar = getattr(app_cls, "_cli_eliminar", None)
    if callable(old_cli_eliminar) and not getattr(app_cls, "_mobile_panel_cli_delete_wrapped_v29", False):
        def _cli_eliminar_mobile_cleanup(self, *args, **kwargs):
            result = old_cli_eliminar(self, *args, **kwargs)
            try:
                removed = _mobile_purge_deleted_client_docs(self)
                if removed:
                    refresher = getattr(self, "_mobile_panel_refresh", None)
                    if callable(refresher):
                        refresher(silent=True)
            except Exception as exc:
                log_exception("APP_MOVIL", "MOBILE_CLEANUP_AFTER_CLIENT_DELETE", exc)
            return result
        app_cls._cli_eliminar = _cli_eliminar_mobile_cleanup
        app_cls._mobile_panel_cli_delete_wrapped_v29 = True

    old_init = getattr(app_cls, "__init__", None)
    if callable(old_init):
        def _init_with_mobile_panel(self, *args, **kwargs):
            old_init(self, *args, **kwargs)
            try:
                _crear_tab_mobile(self)
                styler = getattr(self, "_aplicar_estilo_moderno_recursivo", None)
                if callable(styler):
                    try:
                        styler(getattr(self, "_tab_mobile", self))
                    except Exception:
                        pass
            except Exception as exc:
                log_exception("APP_MOVIL", "MOBILE_PANEL_INIT", exc)
        app_cls.__init__ = _init_with_mobile_panel

    app_cls._mobile_panel_methods_bound_v60 = True
