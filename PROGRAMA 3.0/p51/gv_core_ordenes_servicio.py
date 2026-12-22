# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import queue
import threading
import re
import shutil
import uuid
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import gv_core_config as cfg
except Exception:  # pragma: no cover
    cfg = None

from gv_core_utils import resolver_ruta_archivo_generado

try:
    from gv_core_services import (
        _producto_buscar_para_stock as _svc_producto_buscar_para_stock,
        _stock_agregar_movimiento_operacion as _svc_stock_agregar_movimiento_operacion,
        _stock_ensure_root as _svc_stock_ensure_root,
        _stock_recalcular_producto as _svc_stock_recalcular_producto,
        _persist_payloads as _svc_persist_payloads,
        _refresh_ui_domains as _svc_refresh_ui_domains,
    )
except Exception:  # pragma: no cover
    _svc_producto_buscar_para_stock = None
    _svc_stock_agregar_movimiento_operacion = None
    _svc_stock_ensure_root = None
    _svc_stock_recalcular_producto = None
    _svc_persist_payloads = None
    _svc_refresh_ui_domains = None


OS_DEFAULT_DATA = {"_meta": {"next_num": 1, "version": 1}, "items": []}
OS_COLLECTION = "ordenes_servicio"
OS_FOLDER_NAME = "ORDENES DE SERVICIO"
MOBILE_OS_CONSTANCIA_FOLDER = "COMPROBANTES ORDENES DE SERVICIO"

OS_ESTADOS = [
    "Abierta",
    "En reparación",
    "Esperando repuesto",
    "Terminada",
    "Entregada",
    "Anulada",
]
OS_ESTADO_DEFAULT = OS_ESTADOS[0]

OS_GARANTIAS = [
    "Sin garantía",
    "En garantía",
    "Garantía parcial",
    "Reclamo de trabajo anterior",
]
OS_GARANTIA_DEFAULT = OS_GARANTIAS[0]
# V119UN2: la funcionalidad de garantía se mantiene solo como compatibilidad
# interna con órdenes viejas, pero queda oculta de formulario, historial, reportes y PDF.
OS_GARANTIA_UI_ENABLED = False


_OS_FORM_FIELDS = [
    ("fecha", "Fecha"),
    ("cliente", "Cliente"),
    ("domicilio", "Domicilio"),
    ("codigo_postal", "Código postal"),
    ("localidad", "Localidad"),
    ("telefono", "Teléfono"),
    ("provincia", "Provincia"),
    ("ubicacion_tambo", "Ubicación del tambo"),
    ("usina_remitente", "Usina remitente"),
    ("tambo_numero", "Tambo N°"),
    ("equipo_marca", "Características del equipo y marca"),
    ("unidades_ordeno", "Unidades de ordeño"),
    ("tipo_bomba", "Tipo de bomba"),
    ("tipo_pulsado", "Tipo de pulsado"),
    ("caracteristicas_unidades", "Características de unidades de ordeño"),
    ("dia_hora", "Día y hora"),
]


# ---------------------------------------------------------------------------
# Helpers generales
# ---------------------------------------------------------------------------

def _today_str() -> str:
    return datetime.now().strftime("%d/%m/%Y")


def _now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _deepcopy(value: Any) -> Any:
    try:
        return copy.deepcopy(value)
    except Exception:
        return value


def _safe_float(value: Any, default: float = 0.0) -> float:
    try:
        if value is None:
            return default
        s = str(value).strip()
        if not s:
            return default
        s = s.replace("$", "").replace(" ", "")
        # Formato argentino: 1.234,56
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        return float(s)
    except Exception:
        try:
            return float(value)
        except Exception:
            return default


def _fmt_money(value: Any) -> str:
    try:
        num = float(value or 0.0)
    except Exception:
        num = 0.0
    s = f"{num:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_pct(value: Any) -> str:
    try:
        num = float(value or 0.0)
        if abs(num - round(num)) < 1e-9:
            return str(int(round(num)))
        return str(num).replace(".", ",")
    except Exception:
        return str(value or "0")


def _os_estado_normalizar(value: Any) -> str:
    txt = re.sub(r"\s+", " ", str(value or "").strip())
    if not txt:
        return OS_ESTADO_DEFAULT
    wanted = txt.casefold()
    for estado in OS_ESTADOS:
        if estado.casefold() == wanted:
            return estado
    alias = {
        "abierto": "Abierta",
        "pendiente": "Abierta",
        "en reparacion": "En reparación",
        "en reparación": "En reparación",
        "esperando repuestos": "Esperando repuesto",
        "espera repuesto": "Esperando repuesto",
        "finalizada": "Terminada",
        "terminado": "Terminada",
        "entregado": "Entregada",
        "anulado": "Anulada",
    }
    return alias.get(wanted, OS_ESTADO_DEFAULT)


def _os_garantia_normalizar(value: Any) -> str:
    txt = re.sub(r"\s+", " ", str(value or "").strip())
    if not txt:
        return OS_GARANTIA_DEFAULT
    wanted = txt.casefold()
    for estado in OS_GARANTIAS:
        if estado.casefold() == wanted:
            return estado
    alias = {
        "no": "Sin garantía",
        "sin garantia": "Sin garantía",
        "sin garantía": "Sin garantía",
        "fuera de garantia": "Sin garantía",
        "fuera de garantía": "Sin garantía",
        "garantia": "En garantía",
        "garantía": "En garantía",
        "en garantia": "En garantía",
        "en garantía": "En garantía",
        "garantia parcial": "Garantía parcial",
        "garantía parcial": "Garantía parcial",
        "parcial": "Garantía parcial",
        "reclamo": "Reclamo de trabajo anterior",
        "reclamo anterior": "Reclamo de trabajo anterior",
        "trabajo anterior": "Reclamo de trabajo anterior",
    }
    return alias.get(wanted, OS_GARANTIA_DEFAULT)


def _os_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if isinstance(value, (int, float)):
        return abs(float(value)) > 0.0000001
    txt = str(value).strip().casefold()
    return txt in {"1", "true", "t", "si", "sí", "s", "yes", "y", "on", "x"}


def _os_no_afectar_cuenta_corriente(record: dict[str, Any] | None) -> bool:
    """Opción manual de la orden: si está activa, la orden no crea ni actualiza
    cargos automáticos en Resúmenes / Cuenta corriente.

    Por compatibilidad acepta varios nombres históricos/posibles, pero el nombre
    oficial desde V118ZW es no_afectar_cuenta_corriente.
    """
    if not isinstance(record, dict):
        return False
    return (
        _os_bool(record.get("no_afectar_cuenta_corriente"))
        or _os_bool(record.get("no_impactar_cuenta_corriente"))
        or _os_bool(record.get("no_impactar_ctacte"))
        or _os_bool(record.get("omitir_ctacte"))
    )


def _sanitize_name(text: Any, fallback: str = "SIN_NOMBRE") -> str:
    s = str(text or "").strip() or fallback
    s = re.sub(r"[\\/:*?\"<>|]+", "-", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s[:90] or fallback


def _parse_date_for_path(fecha: str) -> tuple[str, str, str]:
    s = str(fecha or "").strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%Y"), dt.strftime("%m"), dt.strftime("%Y%m%d")
        except Exception:
            pass
    dt = datetime.now()
    return dt.strftime("%Y"), dt.strftime("%m"), dt.strftime("%Y%m%d")


def _shape_os_data(data: Any) -> dict[str, Any]:
    payload = dict(data or {}) if isinstance(data, dict) else {}
    meta = payload.setdefault("_meta", {})
    if not isinstance(meta, dict):
        meta = {}
        payload["_meta"] = meta
    meta.setdefault("next_num", 1)
    meta.setdefault("version", 1)
    items = payload.setdefault("items", [])
    if not isinstance(items, list):
        payload["items"] = []
    else:
        for item in items:
            if isinstance(item, dict):
                item["estado"] = _os_estado_normalizar(item.get("estado"))
                item["garantia_estado"] = _os_garantia_normalizar(item.get("garantia_estado"))
                item.setdefault("garantia_referencia", "")
                item.setdefault("garantia_observaciones", "")
                if not isinstance(item.get("garantia_historial"), list):
                    item["garantia_historial"] = []
                if not isinstance(item.get("adjuntos"), list):
                    item["adjuntos"] = []
                item["adjuntos"] = _os_adjuntos_normalize(item.get("adjuntos"))
                item.setdefault("adjuntos_carpeta", "")
                if not isinstance(item.get("adjuntos_warnings"), list):
                    item["adjuntos_warnings"] = []
                if not isinstance(item.get("comprobantes_generados"), list):
                    item["comprobantes_generados"] = []
    return payload


def _json_load(path: str, default: Any) -> Any:
    try:
        if not os.path.exists(path):
            return _deepcopy(default)
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return _deepcopy(default)


def _json_save(path: str, data: Any) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path


def _cfg_value(name: str, default: Any) -> Any:
    return getattr(cfg, name, default) if cfg is not None else default


def _base_dir() -> str:
    return str(_cfg_value("BASE_DIR", os.path.join(str(Path.home()), "GestionVaritambo")))


def _archivo_os() -> str:
    return str(_cfg_value("ARCHIVO_ORDENES_SERVICIO", os.path.join(_base_dir(), "ordenes_servicio.json")))


def _carpeta_os() -> str:
    return str(_cfg_value("CARPETA_ORDENES_SERVICIO", os.path.join(_base_dir(), OS_FOLDER_NAME)))


def _open_path(path: str) -> None:
    p = str(path or "").strip()
    if not p:
        return
    try:
        from gv_core_utils import resolver_ruta_archivo_generado
        ext = os.path.splitext(p)[1].lower()
        p = resolver_ruta_archivo_generado(p, kind=("pdf" if ext == ".pdf" else "general"), search=True)
    except Exception:
        pass
    try:
        if os.name == "nt":
            os.startfile(p)  # type: ignore[attr-defined]
        else:
            webbrowser.open(Path(p).as_uri())
    except Exception:
        try:
            webbrowser.open(p)
        except Exception:
            pass



def _os_format_file_size(value: Any) -> str:
    try:
        n = int(value or 0)
    except Exception:
        n = 0
    if n <= 0:
        return ""
    units = ["B", "KB", "MB", "GB"]
    size = float(n)
    idx = 0
    while size >= 1024 and idx < len(units) - 1:
        size /= 1024.0
        idx += 1
    if idx == 0:
        return f"{int(size)} {units[idx]}"
    return f"{size:.1f} {units[idx]}".replace(".", ",")


def _os_adjuntos_normalize(adjuntos: Any) -> list[dict[str, Any]]:
    """Normaliza la lista de fotos/archivos adjuntos de una orden."""
    out: list[dict[str, Any]] = []
    for raw in list(adjuntos or []):
        if isinstance(raw, str):
            raw = {"path": raw, "nombre": os.path.basename(raw)}
        if not isinstance(raw, dict):
            continue
        nombre = str(raw.get("nombre") or raw.get("name") or "").strip()
        path = str(raw.get("path") or raw.get("ruta") or "").strip()
        src = str(raw.get("_source_path") or raw.get("source_path") or raw.get("origen_path") or "").strip()
        if not nombre:
            nombre = os.path.basename(path or src)
        if not nombre:
            nombre = "archivo"
        meta = {
            "nombre": nombre,
            "path": path,
            "size_bytes": int(_safe_float(raw.get("size_bytes") or raw.get("tamano_bytes") or 0, 0)),
            "added_at": str(raw.get("added_at") or raw.get("agregado_at") or _now_iso()),
        }
        if src:
            meta["_source_path"] = src
        if raw.get("tipo"):
            meta["tipo"] = str(raw.get("tipo") or "")
        out.append(meta)
    return out


def _os_adjuntos_count(record: dict[str, Any]) -> int:
    try:
        return len(_os_adjuntos_normalize((record or {}).get("adjuntos")))
    except Exception:
        return 0


def _os_adjuntos_folder(record: dict[str, Any], pdf_path: str = "") -> str:
    base = ""
    if pdf_path:
        try:
            base = os.path.dirname(str(pdf_path))
        except Exception:
            base = ""
    if not base:
        try:
            base = os.path.join(
                _carpeta_os(),
                _sanitize_name(str((record or {}).get("cliente") or "SIN CLIENTE").split("|", 1)[0].strip() or "SIN CLIENTE"),
            )
        except Exception:
            base = _carpeta_os()
    numero = _sanitize_name((record or {}).get("numero") or (record or {}).get("uid") or "SIN_NUMERO")
    return os.path.join(base, f"Adjuntos_{numero}")


def _os_unique_dest_path(folder: str, filename: str) -> str:
    os.makedirs(folder, exist_ok=True)
    name = _sanitize_name(os.path.basename(filename or "archivo"), fallback="archivo")
    stem, ext = os.path.splitext(name)
    if not stem:
        stem = "archivo"
    dest = os.path.join(folder, stem + ext)
    if not os.path.exists(dest):
        return dest
    for i in range(2, 1000):
        cand = os.path.join(folder, f"{stem}_{i}{ext}")
        if not os.path.exists(cand):
            return cand
    return os.path.join(folder, f"{stem}_{uuid.uuid4().hex[:8]}{ext}")


def _os_adjuntos_sync_record(self, record: dict[str, Any], pdf_path: str = "") -> dict[str, Any]:
    """Copia al guardar los adjuntos pendientes a la carpeta de la orden."""
    warnings: list[str] = []
    copied: list[dict[str, Any]] = []
    normalizados = _os_adjuntos_normalize((record or {}).get("adjuntos"))
    if not normalizados:
        record["adjuntos"] = []
        record["adjuntos_warnings"] = []
        record["adjuntos_carpeta"] = ""
        return {"copied": [], "warnings": [], "folder": ""}

    folder = _os_adjuntos_folder(record, pdf_path)
    final: list[dict[str, Any]] = []
    for adj in normalizados:
        src = str(adj.get("_source_path") or "").strip()
        path = str(adj.get("path") or "").strip()
        nombre = str(adj.get("nombre") or os.path.basename(path or src) or "archivo")
        if src:
            try:
                if not os.path.exists(src):
                    warnings.append(f"No se encontró el adjunto pendiente: {nombre}")
                    meta = dict(adj)
                    meta.pop("_source_path", None)
                    final.append(meta)
                    continue
                dest = _os_unique_dest_path(folder, os.path.basename(nombre or src))
                try:
                    same = os.path.abspath(src) == os.path.abspath(dest)
                except Exception:
                    same = False
                if not same:
                    shutil.copy2(src, dest)
                else:
                    dest = src
                meta = {
                    "nombre": os.path.basename(dest),
                    "path": dest,
                    "size_bytes": os.path.getsize(dest) if os.path.exists(dest) else int(adj.get("size_bytes") or 0),
                    "added_at": str(adj.get("added_at") or _now_iso()),
                }
                if adj.get("tipo"):
                    meta["tipo"] = str(adj.get("tipo") or "")
                final.append(meta)
                copied.append(meta)
            except Exception as exc:
                warnings.append(f"No se pudo copiar el adjunto {nombre}: {exc}")
                meta = dict(adj)
                meta.pop("_source_path", None)
                final.append(meta)
        else:
            meta = dict(adj)
            meta.pop("_source_path", None)
            final.append(meta)
    folder_final = folder
    if final and not copied:
        for meta in final:
            try:
                pth = str((meta or {}).get("path") or "").strip()
                if pth:
                    folder_final = os.path.dirname(pth)
                    break
            except Exception:
                pass
    record["adjuntos"] = final
    record["adjuntos_warnings"] = warnings
    record["adjuntos_carpeta"] = folder_final if final else ""
    return {"copied": copied, "warnings": warnings, "folder": folder_final if final else ""}


def _os_adjuntos_refresh(self) -> None:
    tv = getattr(self, "os_adjuntos_tree", None)
    if tv is None:
        return
    try:
        self.os_adjuntos = _os_adjuntos_normalize(getattr(self, "os_adjuntos", []) or [])
        for iid in tv.get_children():
            tv.delete(iid)
        for idx, item in enumerate(list(getattr(self, "os_adjuntos", []) or [])):
            path = str(item.get("path") or item.get("_source_path") or "")
            estado = "Copiado" if item.get("path") else "Pendiente"
            existe = os.path.exists(path) if path else False
            if item.get("path") and not existe:
                estado = "No encontrado"
            tv.insert("", "end", iid=str(idx), values=(
                item.get("nombre", ""),
                _os_format_file_size(item.get("size_bytes", 0)),
                estado,
                path,
            ))
    except Exception:
        pass


def _os_adjunto_selected_index(self) -> int | None:
    try:
        sel = self.os_adjuntos_tree.selection()
        if not sel:
            return None
        return int(sel[0])
    except Exception:
        return None


def _os_adjuntos_add_files(self) -> None:
    try:
        paths = filedialog.askopenfilenames(
            title="Seleccionar fotos o archivos para la orden",
            filetypes=[
                ("Fotos y archivos comunes", "*.jpg *.jpeg *.png *.webp *.bmp *.pdf *.doc *.docx *.xls *.xlsx *.txt"),
                ("Imágenes", "*.jpg *.jpeg *.png *.webp *.bmp"),
                ("PDF", "*.pdf"),
                ("Todos los archivos", "*.*"),
            ],
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo abrir el selector de archivos.\n\n{exc}")
        return
    if not paths:
        return
    actuales = _os_adjuntos_normalize(getattr(self, "os_adjuntos", []) or [])
    known = {str(a.get("path") or a.get("_source_path") or "").strip() for a in actuales}
    for path in paths:
        p = str(path or "").strip()
        if not p or p in known:
            continue
        try:
            size = os.path.getsize(p) if os.path.exists(p) else 0
        except Exception:
            size = 0
        actuales.append({
            "nombre": os.path.basename(p),
            "path": "",
            "_source_path": p,
            "size_bytes": size,
            "added_at": _now_iso(),
        })
        known.add(p)
    self.os_adjuntos = actuales
    _os_adjuntos_refresh(self)


def _os_adjuntos_open_selected(self) -> None:
    idx = _os_adjunto_selected_index(self)
    if idx is None:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná un adjunto para abrir.", parent=getattr(self, "os_tab_frame", None))
        return
    try:
        item = list(getattr(self, "os_adjuntos", []) or [])[idx]
        path = str(item.get("path") or item.get("_source_path") or "").strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("Órdenes de servicio", "No se encontró el archivo adjunto seleccionado.", parent=getattr(self, "os_tab_frame", None))
            return
        _open_path(path)
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo abrir el adjunto.\n\n{exc}")


def _os_adjuntos_remove_selected(self) -> None:
    idx = _os_adjunto_selected_index(self)
    if idx is None:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná un adjunto para quitar.", parent=getattr(self, "os_tab_frame", None))
        return
    try:
        item = list(getattr(self, "os_adjuntos", []) or [])[idx]
        nombre = str(item.get("nombre") or "archivo")
        ok = messagebox.askyesno(
            "Órdenes de servicio",
            f"¿Quitar este adjunto de la orden?\n\n{nombre}\n\nNo se borra el archivo físico de la carpeta, solo se quita de esta orden.",
            parent=getattr(self, "os_tab_frame", None),
        )
        if not ok:
            return
        adjuntos = list(getattr(self, "os_adjuntos", []) or [])
        del adjuntos[idx]
        self.os_adjuntos = adjuntos
        _os_adjuntos_refresh(self)
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo quitar el adjunto.\n\n{exc}")


def _os_adjuntos_open_folder_current(self) -> None:
    try:
        idx = _os_adjunto_selected_index(self)
        if idx is not None:
            item = list(getattr(self, "os_adjuntos", []) or [])[idx]
            path = str(item.get("path") or item.get("_source_path") or "").strip()
            folder = os.path.dirname(path) if path else ""
            if folder and os.path.exists(folder):
                _open_path(folder)
                return
        record = _os_current_record_by_uid(self)
        folder = str((record or {}).get("adjuntos_carpeta") or "").strip()
        if folder and os.path.exists(folder):
            _open_path(folder)
            return
        messagebox.showwarning(
            "Órdenes de servicio",
            "Todavía no hay carpeta de adjuntos para esta orden.\n\nAgregá archivos y guardá la orden para copiarlos a su carpeta.",
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo abrir la carpeta de adjuntos.\n\n{exc}")


def _os_hist_open_adjuntos_folder(self) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        return
    folder = str((r or {}).get("adjuntos_carpeta") or "").strip()
    if not folder:
        pdf_path = str((r or {}).get("pdf_path") or "").strip()
        if pdf_path:
            folder = _os_adjuntos_folder(r, pdf_path)
    if folder and os.path.exists(folder):
        _open_path(folder)
        return
    messagebox.showwarning("Órdenes de servicio", "Esta orden no tiene carpeta de adjuntos disponible.", parent=getattr(self, "os_tab_frame", None))



# ---------------------------------------------------------------------------
# Paso 9: acciones comerciales desde Órdenes de servicio
# ---------------------------------------------------------------------------

def _os_select_main_tab_by_text(self, text: str) -> bool:
    nb = getattr(self, "notebook", None)
    if nb is None:
        return False
    wanted = str(text or "").strip().casefold()
    try:
        for tab_id in nb.tabs():
            if str(nb.tab(tab_id, "text") or "").strip().casefold() == wanted:
                nb.select(tab_id)
                return True
    except Exception:
        pass
    return False


def _os_select_subtab_by_text(nb: Any, text: str) -> bool:
    if nb is None:
        return False
    wanted = str(text or "").strip().casefold()
    try:
        for tab_id in nb.tabs():
            if str(nb.tab(tab_id, "text") or "").strip().casefold() == wanted:
                nb.select(tab_id)
                return True
    except Exception:
        pass
    return False


def _os_cliente_base_name(record: dict[str, Any]) -> str:
    txt = str((record or {}).get("cliente") or "").strip()
    if "| CUIT:" in txt:
        txt = txt.split("| CUIT:", 1)[0].strip()
    return txt


def _os_select_cliente_in_combo_by_name(self, var_name: str, combo_name: str, cliente: str) -> bool:
    cliente_name = str(cliente or "").strip()
    if not cliente_name:
        return False
    var = getattr(self, var_name, None)
    combo = getattr(self, combo_name, None)
    vals: list[str] = []
    try:
        vals = list(combo.cget("values") or []) if combo is not None else []
    except Exception:
        try:
            vals = list(combo["values"] or []) if combo is not None else []
        except Exception:
            vals = []
    wanted = cliente_name.casefold()
    selected = ""
    for val in vals:
        base = str(val or "").split("| CUIT:", 1)[0].strip()
        if base.casefold() == wanted:
            selected = str(val or "")
            break
    if not selected:
        for val in vals:
            base = str(val or "").split("| CUIT:", 1)[0].strip()
            if wanted and (wanted in base.casefold() or base.casefold() in wanted):
                selected = str(val or "")
                break
    if not selected:
        selected = cliente_name
    try:
        if var is not None:
            var.set(selected)
        return True
    except Exception:
        return False


def _os_factura_context_get(self) -> dict[str, Any]:
    ctx = getattr(self, "_fac_origen_orden_servicio_ctx", None)
    return dict(ctx) if isinstance(ctx, dict) else {}


def _os_factura_context_orders(ctx: dict[str, Any] | None) -> list[dict[str, Any]]:
    """Normaliza el vínculo Facturación / Órdenes de servicio.

    Versiones anteriores guardaban un solo vínculo en claves planas
    (uid/numero/cliente). Desde V118ZU se permite una factura preparada
    desde varias órdenes del mismo cliente, por eso se usa una lista
    ordenes, manteniendo las claves planas por compatibilidad.
    """
    ctx = ctx if isinstance(ctx, dict) else {}
    out: list[dict[str, Any]] = []
    raw = ctx.get("ordenes")
    if isinstance(raw, list):
        for row in raw:
            if not isinstance(row, dict):
                continue
            uid = str(row.get("uid") or "").strip()
            if not uid:
                continue
            out.append({
                "uid": uid,
                "numero": str(row.get("numero") or "").strip(),
                "cliente": str(row.get("cliente") or "").strip(),
                "ctacte_item_id": int(row.get("ctacte_item_id", 0) or 0),
            })
    elif str(ctx.get("uid") or "").strip():
        out.append({
            "uid": str(ctx.get("uid") or "").strip(),
            "numero": str(ctx.get("numero") or "").strip(),
            "cliente": str(ctx.get("cliente") or "").strip(),
            "ctacte_item_id": int(ctx.get("ctacte_item_id", 0) or 0),
        })
    seen: set[str] = set()
    clean: list[dict[str, Any]] = []
    for row in out:
        uid = str(row.get("uid") or "").strip()
        if not uid or uid in seen:
            continue
        seen.add(uid)
        clean.append(row)
    return clean


def _os_factura_context_add_order(ctx: dict[str, Any] | None, record: dict[str, Any]) -> dict[str, Any]:
    ctx = ctx if isinstance(ctx, dict) else {}
    orders = _os_factura_context_orders(ctx)
    uid = str((record or {}).get("uid") or "").strip()
    if uid and uid not in {str(o.get("uid") or "").strip() for o in orders}:
        cc = (record.get("cuenta_corriente") or {}) if isinstance(record.get("cuenta_corriente"), dict) else {}
        orders.append({
            "uid": uid,
            "numero": str((record or {}).get("numero") or "").strip(),
            # Guardar el nombre base evita falsos cruces con Remitos, donde el
            # cliente no siempre incluye el sufijo "| CUIT: ...".
            "cliente": _os_cliente_base_name(record),
            "ctacte_item_id": int(cc.get("item_id", 0) or 0),
        })
    cliente = ""
    for row in orders:
        cliente = str(row.get("cliente") or "").strip()
        if cliente:
            break
    uids = [str(o.get("uid") or "").strip() for o in orders if str(o.get("uid") or "").strip()]
    numeros = [str(o.get("numero") or "").strip() for o in orders if str(o.get("numero") or "").strip()]
    ids = [int(o.get("ctacte_item_id", 0) or 0) for o in orders if int(o.get("ctacte_item_id", 0) or 0) > 0]
    return {
        "ordenes": orders,
        "uids": uids,
        "numeros": numeros,
        "ctacte_item_ids": ids,
        "cliente": cliente,
        # Compatibilidad con V118ZS/V118ZT y con servicios que esperan una clave plana.
        "uid": ",".join(uids),
        "numero": ", ".join(numeros),
        "ctacte_item_id": ids[0] if len(ids) == 1 else 0,
    }


def _os_factura_context_clear(self) -> None:
    try:
        self._fac_origen_orden_servicio_ctx = {}
    except Exception:
        pass
    try:
        _os_factura_context_update_ui(self)
    except Exception:
        pass


def _os_factura_context_update_ui(self) -> None:
    ctx = _os_factura_context_get(self)
    orders = _os_factura_context_orders(ctx)
    frame = getattr(self, "fac_os_ctx_frame", None)
    var = getattr(self, "fac_os_ctx_var", None)
    if var is not None:
        txt = ""
        if orders:
            numeros = [str(o.get("numero") or o.get("uid") or "").strip() for o in orders]
            numeros = [n for n in numeros if n]
            etiqueta = ", ".join(numeros[:4])
            if len(numeros) > 4:
                etiqueta += f" +{len(numeros) - 4}"
            txt = f"Origen órdenes de servicio activas ({len(orders)}): {etiqueta}"
            cliente = str(ctx.get("cliente") or "").strip()
            if cliente:
                txt += f" | {cliente}"
            txt += " | permite sumar más órdenes e ítems manuales"
        try:
            var.set(txt)
        except Exception:
            pass
    if frame is None:
        return
    try:
        if orders:
            if not frame.winfo_manager():
                kwargs = dict(getattr(self, "_fac_os_ctx_pack_kwargs", {}) or {})
                target = getattr(self, "fac_items_lf", None)
                if target is not None:
                    kwargs.setdefault("before", target)
                frame.pack(**kwargs)
        else:
            if frame.winfo_manager():
                frame.pack_forget()
    except Exception:
        pass


def _os_factura_context_install_ui(self) -> None:
    try:
        if hasattr(self, "fac_os_ctx_frame") or not hasattr(self, "fac_tab_emit") or not hasattr(self, "fac_items_lf"):
            _os_factura_context_update_ui(self)
            return
        frame = tk.Frame(self.fac_tab_emit)
        self.fac_os_ctx_frame = frame
        self._fac_os_ctx_pack_kwargs = {"fill": "x", "padx": 10, "pady": (0, 8)}
        self.fac_os_ctx_var = tk.StringVar(value="")
        tk.Label(frame, textvariable=self.fac_os_ctx_var, fg="#566573").pack(side="left")
        tk.Button(frame, text="Quitar vínculo", command=lambda: _os_factura_context_clear(self)).pack(side="right")
        try:
            frame.pack(fill="x", padx=10, pady=(0, 8), before=self.fac_items_lf)
            frame.pack_forget()
        except Exception:
            pass
        _os_factura_context_update_ui(self)
    except Exception:
        pass


def _os_find_current_record_by_uid_in_data(self, uid: Any) -> dict[str, Any] | None:
    uid_txt = str(uid or "").strip()
    if not uid_txt:
        return None
    data = _os_ensure_data(self)
    for row in list(data.get("items") or []):
        if isinstance(row, dict) and str(row.get("uid") or "") == uid_txt:
            return row
    return None


def _os_add_conversion(self, record: dict[str, Any], tipo: str, detalle: str = "", **extra: Any) -> None:
    uid = str((record or {}).get("uid") or "").strip()
    if not uid:
        return
    try:
        data = _os_ensure_data(self)
        changed = False
        for row in list(data.get("items") or []):
            if isinstance(row, dict) and str(row.get("uid") or "") == uid:
                conv = row.setdefault("comprobantes_generados", [])
                if not isinstance(conv, list):
                    conv = []
                    row["comprobantes_generados"] = conv
                entry = {
                    "tipo": str(tipo or "").strip(),
                    "detalle": str(detalle or "").strip(),
                    "at": _now_iso(),
                }
                for k, v in extra.items():
                    if v not in (None, ""):
                        entry[k] = v
                conv.append(entry)
                row["actualizado_at"] = _now_iso()
                changed = True
                break
        if changed:
            setattr(self, "ordenes_servicio", data)
            _os_save_data(self)
            try:
                _os_hist_refresh(self)
                if uid and hasattr(self, "os_hist_tree"):
                    self.os_hist_tree.selection_set(uid)
                    self.os_hist_tree.focus(uid)
                    _os_hist_on_select(self)
            except Exception:
                pass
    except Exception:
        pass


def _os_factura_ref_key(ref: dict[str, Any]) -> str:
    if not isinstance(ref, dict):
        return ""
    fid = str(ref.get("factura_id") or ref.get("id") or "").strip()
    if fid and fid != "0":
        return f"id:{fid}"
    tipo = str(ref.get("tipo") or "").strip().casefold()
    pv = str(ref.get("pto_vta") or "").strip()
    nro = str(ref.get("nro") or ref.get("numero") or "").strip()
    if tipo or pv or nro:
        return f"cbte:{tipo}|{pv}|{nro}"
    return ""


def _os_facturacion_refs(record: dict[str, Any] | None) -> list[dict[str, Any]]:
    record = record if isinstance(record, dict) else {}
    refs: list[dict[str, Any]] = []
    raw = record.get("facturas_vinculadas")
    if isinstance(raw, list):
        refs.extend([dict(x) for x in raw if isinstance(x, dict)])
    fac = record.get("facturacion")
    if isinstance(fac, dict):
        raw2 = fac.get("facturas")
        if isinstance(raw2, list):
            refs.extend([dict(x) for x in raw2 if isinstance(x, dict)])
        ult = fac.get("ultima_factura")
        if isinstance(ult, dict):
            refs.append(dict(ult))
    seen: set[str] = set()
    clean: list[dict[str, Any]] = []
    for ref in refs:
        key = _os_factura_ref_key(ref) or repr(sorted(ref.items()))
        if key in seen:
            continue
        seen.add(key)
        clean.append(ref)
    return clean


def _os_facturacion_estado(record: dict[str, Any] | None) -> str:
    record = record if isinstance(record, dict) else {}
    fac = record.get("facturacion")
    if isinstance(fac, dict):
        estado = str(fac.get("estado") or "").strip()
        if estado:
            return estado
    if bool(record.get("facturado", False)) or bool(_os_facturacion_refs(record)):
        return "Facturada"
    return "No facturada"


def _os_facturacion_hist_label(record: dict[str, Any] | None) -> str:
    estado = _os_facturacion_estado(record)
    if estado != "Facturada":
        return "No"
    refs = _os_facturacion_refs(record)
    if not refs:
        return "Sí"
    ult = refs[-1]
    tipo = str(ult.get("tipo") or "Factura").strip()
    pv = str(ult.get("pto_vta") or "").strip()
    nro = str(ult.get("nro") or ult.get("numero") or "").strip()
    comp = f"{pv}-{nro}".strip("-")
    return comp or tipo or "Sí"


def _os_factura_ref_from_record(factura_rec: dict[str, Any] | None, pdf_path: str = "") -> dict[str, Any]:
    rec = factura_rec if isinstance(factura_rec, dict) else {}
    return {
        "factura_id": int(rec.get("id", 0) or 0),
        "fecha": str(rec.get("fecha") or ""),
        "tipo": str(rec.get("tipo") or "Factura"),
        "pto_vta": str(rec.get("pto_vta") or ""),
        "nro": str(rec.get("nro") or ""),
        "cae": str(rec.get("cae") or ""),
        "estado": str(rec.get("estado") or ""),
        "cliente": str(rec.get("cliente") or ""),
        "total": float(_safe_float(rec.get("total", 0), 0)),
        "pdf_path": str(pdf_path or rec.get("pdf_path") or ""),
        "at": _now_iso(),
    }


def _os_factura_uids_from_record(factura_rec: dict[str, Any] | None) -> list[str]:
    rec = factura_rec if isinstance(factura_rec, dict) else {}
    uids: list[str] = []
    for raw in list(rec.get("origen_ordenes_servicio_uids") or []):
        uid = str(raw or "").strip()
        if uid and uid not in uids:
            uids.append(uid)
    raw_flat = str(rec.get("origen_orden_servicio_uid") or "").strip()
    if raw_flat:
        for part in raw_flat.split(","):
            uid = str(part or "").strip()
            if uid and uid not in uids:
                uids.append(uid)
    for row in list(rec.get("origen_ordenes_servicio") or []):
        if isinstance(row, dict):
            uid = str(row.get("uid") or "").strip()
            if uid and uid not in uids:
                uids.append(uid)
    return uids


def _os_facturacion_append_ref_to_row(row: dict[str, Any], factura_ref: dict[str, Any]) -> bool:
    if not isinstance(row, dict) or not isinstance(factura_ref, dict):
        return False
    refs = _os_facturacion_refs(row)
    new_key = _os_factura_ref_key(factura_ref)
    if new_key and any(_os_factura_ref_key(r) == new_key for r in refs):
        return False
    refs.append(copy.deepcopy(factura_ref))
    row["facturado"] = True
    row["facturado_fecha"] = str(factura_ref.get("fecha") or "")
    row["facturacion_estado"] = str(factura_ref.get("estado") or "Facturada")
    row["factura_vinculada_id"] = int(factura_ref.get("factura_id", 0) or 0)
    row["factura_vinculada_tipo"] = str(factura_ref.get("tipo") or "")
    row["factura_vinculada_pto_vta"] = str(factura_ref.get("pto_vta") or "")
    row["factura_vinculada_nro"] = str(factura_ref.get("nro") or "")
    row["factura_vinculada_cae"] = str(factura_ref.get("cae") or "")
    row["factura_vinculada_pdf"] = str(factura_ref.get("pdf_path") or "")
    row["facturas_vinculadas"] = refs
    row["facturacion"] = {
        "estado": "Facturada",
        "facturado": True,
        "fecha": str(factura_ref.get("fecha") or ""),
        "ultima_factura": copy.deepcopy(factura_ref),
        "facturas": copy.deepcopy(refs),
    }
    conv = row.setdefault("comprobantes_generados", [])
    if not isinstance(conv, list):
        conv = []
        row["comprobantes_generados"] = conv
    comp = f"{factura_ref.get('pto_vta','')}-{factura_ref.get('nro','')}".strip("-")
    detalle = f"Factura emitida/vinculada {factura_ref.get('tipo','Factura')} {comp}".strip()
    conv.append({
        "tipo": "FACTURA_EMITIDA",
        "detalle": detalle,
        "at": _now_iso(),
        "factura_id": int(factura_ref.get("factura_id", 0) or 0),
        "numero": comp,
        "cae": str(factura_ref.get("cae") or ""),
        "pdf_path": str(factura_ref.get("pdf_path") or ""),
    })
    row["actualizado_at"] = _now_iso()
    return True


def _os_mark_orders_facturadas_desde_factura(self, factura_rec: dict[str, Any] | None, pdf_path: str = "") -> dict[str, Any]:
    uids = _os_factura_uids_from_record(factura_rec)
    if not uids:
        return {"updated": 0, "missing": []}
    data = _os_ensure_data(self)
    factura_ref = _os_factura_ref_from_record(factura_rec, pdf_path)
    uid_set = {str(u or "").strip() for u in uids if str(u or "").strip()}
    found: set[str] = set()
    updated = 0
    for row in list(data.get("items") or []):
        if not isinstance(row, dict):
            continue
        uid = str(row.get("uid") or "").strip()
        if uid and uid in uid_set:
            found.add(uid)
            if _os_facturacion_append_ref_to_row(row, factura_ref):
                updated += 1
    missing = sorted(uid_set - found)
    if updated:
        setattr(self, "ordenes_servicio", data)
        _os_save_data(self)
        try:
            _os_hist_refresh(self)
            _os_hist_on_select(self)
        except Exception:
            pass
    return {"updated": updated, "missing": missing}


def _os_hist_open_factura_pdf(self) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        return
    refs = _os_facturacion_refs(r)
    if not refs:
        messagebox.showwarning("Órdenes de servicio", "Esta orden no tiene factura vinculada.", parent=getattr(self, "os_tab_frame", None))
        return
    for ref in reversed(refs):
        path = str(ref.get("pdf_path") or "").strip()
        path = resolver_ruta_archivo_generado(path, source=self, kind="pdf", search=True)
        if path and os.path.exists(path):
            _open_path(path)
            return
    detalle = []
    for ref in refs[-5:]:
        comp = f"{ref.get('tipo','Factura')} {ref.get('pto_vta','')}-{ref.get('nro','')}".strip()
        path = str(ref.get("pdf_path") or "").strip()
        detalle.append(f"- {comp} | {path or 'sin ruta PDF'}")
    messagebox.showwarning(
        "Órdenes de servicio",
        "La orden tiene factura vinculada, pero no se encontró un PDF existente para abrir.\n\n" + "\n".join(detalle),
        parent=getattr(self, "os_tab_frame", None),
    )


def _os_record_to_factura_items(record: dict[str, Any]) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    iva_pct = _safe_float((record or {}).get("iva_pct", 21), 21)
    for rep in list((record or {}).get("repuestos") or []):
        if not isinstance(rep, dict):
            continue
        desc = str(rep.get("descripcion") or "").strip()
        codigo = str(rep.get("codigo") or "").strip()
        qty = _safe_float(rep.get("cantidad", 0), 0)
        unit = _safe_float(rep.get("precio", 0), 0)
        if qty <= 0 or (not desc and not codigo):
            continue
        item = {
            "codigo": codigo,
            "producto_id": (int(rep.get("producto_id") or 0) or None),
            "desc": desc or codigo,
            "um": "07",
            "um_desc": "UNIDAD",
            "qty": qty,
            "unit": unit,
            "iva_pct": iva_pct,
        }
        items.append(item)
    mano = _safe_float((record or {}).get("mano_obra_precio", 0), 0)
    detalle_mo = str((record or {}).get("detalle_mano_obra") or "").strip()
    if mano > 0 or detalle_mo:
        # Al preparar una factura desde una orden, el ítem de mano de obra
        # debe salir con una descripción fija y limpia para AFIP/PDF.
        # El detalle técnico de la orden queda en la orden/PDF de orden,
        # pero no se arrastra a la descripción del ítem facturado.
        items.append({
            "codigo": "",
            "producto_id": None,
            "desc": "Servicio, mano de obra y viaje",
            "um": "07",
            "um_desc": "UNIDAD",
            "qty": 1.0,
            "unit": mano,
            "iva_pct": iva_pct,
        })
    if not items:
        items.append({
            "codigo": "",
            "producto_id": None,
            "desc": f"Orden de servicio {record.get('numero','')}",
            "um": "07",
            "um_desc": "UNIDAD",
            "qty": 1.0,
            "unit": _safe_float((record or {}).get("importe", 0), 0),
            "iva_pct": iva_pct,
        })
    return items


def _os_hist_preparar_factura(self) -> None:
    records = _os_hist_selected_records(self)
    if not records:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una o más órdenes para preparar la factura.", parent=getattr(self, "os_tab_frame", None))
        return

    reales: list[dict[str, Any]] = []
    seen: set[str] = set()
    for record in records:
        uid = str((record or {}).get("uid") or "").strip()
        if not uid or uid in seen:
            continue
        real = _os_find_current_record_by_uid_in_data(self, uid) or record
        real_uid = str((real or {}).get("uid") or uid).strip()
        if not real_uid or real_uid in seen:
            continue
        seen.add(real_uid)
        reales.append(real)

    if not reales:
        messagebox.showwarning("Órdenes de servicio", "No se pudo identificar la orden seleccionada.", parent=getattr(self, "os_tab_frame", None))
        return

    cliente_ref = _os_cliente_base_name(reales[0])
    cliente_ref_cf = cliente_ref.casefold()
    for real in reales[1:]:
        cliente = _os_cliente_base_name(real)
        if cliente_ref_cf and cliente and cliente.casefold() != cliente_ref_cf:
            messagebox.showwarning(
                "Órdenes de servicio",
                "Para preparar una sola factura desde varias órdenes, todas tienen que ser del mismo cliente.",
                parent=getattr(self, "os_tab_frame", None),
            )
            return

    ya_facturadas = [r for r in reales if _os_facturacion_estado(r) == "Facturada"]
    if ya_facturadas:
        nums = [str(r.get("numero") or r.get("uid") or "").strip() for r in ya_facturadas]
        nums = [n for n in nums if n]
        detalle = ", ".join(nums[:8])
        if len(nums) > 8:
            detalle += f" y {len(nums) - 8} más"
        try:
            continuar = messagebox.askyesno(
                "Órdenes de servicio",
                "Hay orden(es) que ya figuran como facturadas:\n\n"
                f"{detalle}\n\n"
                "¿Querés cargarlas igual en la factura en preparación?",
                parent=getattr(self, "os_tab_frame", None),
            )
        except Exception:
            continuar = False
        if not continuar:
            return

    try:
        _os_select_main_tab_by_text(self, "Facturación")
        _os_select_subtab_by_text(getattr(self, "fac_subnb", None), "Emisión")
        _os_factura_context_install_ui(self)

        ctx_actual = _os_factura_context_get(self)
        ordenes_actuales = _os_factura_context_orders(ctx_actual)
        cliente_ctx = str(ctx_actual.get("cliente") or "").strip()
        if ordenes_actuales and cliente_ctx and cliente_ref and cliente_ctx.casefold() != cliente_ref.casefold():
            messagebox.showwarning(
                "Órdenes de servicio",
                "La factura en preparación ya tiene órdenes de otro cliente.\n\n"
                "Usá 'Quitar vínculo' o emití/cancelá esa factura antes de cargar órdenes de otro cliente.",
                parent=getattr(self, "fac_tab_emit", None),
            )
            return

        try:
            rem_ctx = getattr(self, '_fac_origen_remito_ctx', None)
            if isinstance(rem_ctx, dict):
                rem_cliente = str(rem_ctx.get('cliente', '') or rem_ctx.get('detalle', '') or '').strip()
                if rem_cliente and cliente_ref and rem_cliente.casefold() != cliente_ref.casefold():
                    messagebox.showwarning(
                        "Órdenes de servicio",
                        "La factura en preparación ya tiene remitos de otro cliente.\n\n"
                        "No se puede sumar esta orden a esa factura.",
                        parent=getattr(self, "fac_tab_emit", None),
                    )
                    return
        except Exception:
            pass

        uids_actuales = {str(o.get("uid") or "").strip() for o in ordenes_actuales}
        nuevas = [r for r in reales if str((r or {}).get("uid") or "").strip() not in uids_actuales]
        if not nuevas:
            messagebox.showinfo(
                "Órdenes de servicio",
                "La orden seleccionada ya estaba cargada en la factura en preparación.\n\n"
                "No se duplicaron ítems.",
                parent=getattr(self, "fac_tab_emit", None),
            )
            return

        _os_select_cliente_in_combo_by_name(self, "fac_sel_var", "fac_combo", cliente_ref)
        try:
            if hasattr(self, "_fac_on_cliente_selected"):
                self._fac_on_cliente_selected(None)
        except Exception:
            pass
        try:
            self.fac_fecha_var.set(_today_str())
        except Exception:
            pass

        try:
            has_rep = any(len([it for it in list((r or {}).get("repuestos") or []) if isinstance(it, dict)]) > 0 for r in nuevas)
            has_mo = any(_safe_float((r or {}).get("mano_obra_precio", 0), 0) > 0 or str((r or {}).get("detalle_mano_obra") or "").strip() for r in nuevas)
            if ordenes_actuales:
                # Si ya había una factura en armado, no degradar el concepto actual.
                current_concept = str(self.fac_concepto_var.get() or "") if hasattr(self, "fac_concepto_var") else ""
                if has_rep and has_mo:
                    self.fac_concepto_var.set("Productos y Servicios")
                elif not current_concept:
                    self.fac_concepto_var.set("Servicios" if has_mo and not has_rep else "Productos")
            else:
                if has_rep and has_mo:
                    self.fac_concepto_var.set("Productos y Servicios")
                elif has_mo and not has_rep:
                    self.fac_concepto_var.set("Servicios")
                else:
                    self.fac_concepto_var.set("Productos")
            if hasattr(self, "_fac_on_concepto_changed"):
                self._fac_on_concepto_changed()
        except Exception:
            pass

        try:
            self.fac_iva_var.set(_fmt_pct(nuevas[0].get("iva_pct", 21)).replace(",", "."))
        except Exception:
            pass
        try:
            self.fac_cond_venta_var.set("Cuenta corriente")
        except Exception:
            pass
        try:
            # Si las órdenes ya impactaron en cuenta corriente, la factura preparada
            # no debe duplicar el resumen. Si TODAS fueron marcadas como "No afectar
            # cuenta corriente", se deja habilitado el impacto normal de la factura.
            todas_sin_ctacte = bool(nuevas) and all(_os_no_afectar_cuenta_corriente(r) for r in nuevas) and not ordenes_actuales
            if hasattr(self, "fac_impactar_ctacte_var"):
                self.fac_impactar_ctacte_var.set(bool(todas_sin_ctacte))
            if hasattr(self, "fac_impactar_caja_var"):
                self.fac_impactar_caja_var.set(False)
            if hasattr(self, "_fac_update_impacto_ui"):
                self._fac_update_impacto_ui()
        except Exception:
            pass

        nuevos_items: list[dict[str, Any]] = []
        for real in nuevas:
            for item in _os_record_to_factura_items(real):
                item = dict(item)
                item["origen_orden_servicio_uid"] = str(real.get("uid") or "")
                item["origen_orden_servicio_numero"] = str(real.get("numero") or "")
                item["stock_ya_impactado_por_orden_servicio"] = True
                nuevos_items.append(item)

        items_actuales = list(getattr(self, "fac_items", []) or [])
        if ordenes_actuales:
            self.fac_items = items_actuales + nuevos_items
        else:
            self.fac_items = nuevos_items
        try:
            self._fac_refresh_items()
        except Exception:
            pass

        ctx_nuevo = ctx_actual if ordenes_actuales else {}
        for real in nuevas:
            ctx_nuevo = _os_factura_context_add_order(ctx_nuevo, real)
        self._fac_origen_orden_servicio_ctx = ctx_nuevo
        _os_factura_context_update_ui(self)

        for real in nuevas:
            _os_add_conversion(self, real, "FACTURA_PREPARADA", "Orden sumada en Facturación para revisar y emitir.")

        total_ordenes = len(_os_factura_context_orders(ctx_nuevo))
        msg_accion = "La orden quedó cargada" if len(nuevas) == 1 and total_ordenes == 1 else f"Se sumaron {len(nuevas)} orden(es) a la factura en preparación"
        messagebox.showinfo(
            "Órdenes de servicio",
            f"{msg_accion} en Facturación.\n\n"
            f"Órdenes vinculadas en esta factura: {total_ordenes}.\n"
            "Los ítems se acumulan; no se reinicia la factura al sumar otra orden.\n"
            "Podés agregar ítems manuales desde Facturación antes de emitir.\n\n"
            "No se volverá a descontar stock por los ítems originados en órdenes ni se duplicará el resumen de cuenta.",
            parent=getattr(self, "fac_tab_emit", None),
        )
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo preparar la factura desde la orden.\n\n{type(exc).__name__}: {exc}")


def _os_factura_validate_context(self) -> dict[str, Any] | None:
    ctx = _os_factura_context_get(self)
    orders_ctx = _os_factura_context_orders(ctx)
    if not orders_ctx:
        return None

    rows: list[dict[str, Any]] = []
    for info in orders_ctx:
        uid = str(info.get("uid") or "").strip()
        row = _os_find_current_record_by_uid_in_data(self, uid)
        if not isinstance(row, dict):
            numero = str(info.get("numero") or uid)
            raise ValueError(f"La orden de servicio vinculada {numero} ya no existe. Quitá el vínculo y cargala nuevamente desde Historial de órdenes.")
        rows.append(row)

    try:
        cli = self._fac_get_selected_cliente() if hasattr(self, "_fac_get_selected_cliente") else {}
    except Exception:
        cli = {}
    cli_name = str((cli or {}).get("nombre") or "").strip().casefold()
    cliente_ref = ""
    for row in rows:
        os_name = _os_cliente_base_name(row).casefold()
        if os_name:
            if not cliente_ref:
                cliente_ref = os_name
            elif os_name != cliente_ref:
                raise ValueError("La factura tiene órdenes de servicio de clientes distintos. Quitá el vínculo y preparala nuevamente.")
        if os_name and cli_name and os_name != cli_name:
            raise ValueError("El cliente seleccionado en Facturación ya no coincide con las órdenes de servicio vinculadas.\n\nQuitá el vínculo o volvé a preparar la factura desde Órdenes de servicio.")

    uids = [str(r.get("uid") or "").strip() for r in rows if str(r.get("uid") or "").strip()]
    numeros = [str(r.get("numero") or "").strip() for r in rows if str(r.get("numero") or "").strip()]
    item_ids: list[int] = []
    for r in rows:
        cc = (r.get("cuenta_corriente") or {}) if isinstance(r.get("cuenta_corriente"), dict) else {}
        iid = int(cc.get("item_id", 0) or 0)
        if iid > 0:
            item_ids.append(iid)
    return {
        "ordenes": rows,
        "uids": uids,
        "numeros": numeros,
        "cliente": _os_cliente_base_name(rows[0]) if rows else "",
        "ctacte_item_ids": item_ids,
        "uid": ",".join(uids),
        "numero": ", ".join(numeros),
        "ctacte_item_id": item_ids[0] if len(item_ids) == 1 else 0,
    }


def _os_hist_preparar_recibo(self) -> None:
    record = _os_hist_selected_record(self)
    if not record:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una orden para preparar el recibo.", parent=getattr(self, "os_tab_frame", None))
        return
    uid = str(record.get("uid") or "").strip()
    real = _os_find_current_record_by_uid_in_data(self, uid) or record
    try:
        _os_select_main_tab_by_text(self, "Recibos")
        cliente = _os_cliente_base_name(real)
        _os_select_cliente_in_combo_by_name(self, "rec_cliente_var", "rec_combo", cliente)
        try:
            if hasattr(self, "_rec_on_select_cliente"):
                self._rec_on_select_cliente(None)
        except Exception:
            pass
        try:
            self.rec_pago_fecha.set(_today_str())
        except Exception:
            pass
        try:
            self.rec_pago_monto.set(_fmt_money(real.get("total", 0)))
        except Exception:
            pass
        detalle = f"Pago orden de servicio {real.get('numero','')}"
        try:
            self.rec_pago_obs.set(detalle)
        except Exception:
            pass
        try:
            self.rec_recibo_obs.set(f"Aplicado a Orden de servicio {real.get('numero','')}")
        except Exception:
            pass
        item_id = int((((real.get("cuenta_corriente") or {}) if isinstance(real.get("cuenta_corriente"), dict) else {}).get("item_id", 0)) or 0)
        try:
            if hasattr(self, "_rec_docs_refrescar"):
                self._rec_docs_refrescar()
            if item_id and hasattr(self, "rec_docs_list"):
                self.rec_docs_list.selection_clear(0, "end")
                for idx, row in enumerate(list(getattr(self, "rec_docs_disponibles", []) or [])):
                    try:
                        if int(row.get("item_id", 0) or 0) == item_id:
                            self.rec_docs_list.selection_set(idx)
                            self.rec_docs_list.see(idx)
                            break
                    except Exception:
                        continue
        except Exception:
            pass
        _os_add_conversion(self, real, "RECIBO_PREPARADO", "Orden cargada en Recibos para completar la forma de pago y guardar.")
        messagebox.showinfo(
            "Órdenes de servicio",
            "La orden quedó cargada en Recibos.\n\n"
            "Completá la forma de pago, tocá 'Agregar pago' y después guardá el recibo.",
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo preparar el recibo desde la orden.\n\n{type(exc).__name__}: {exc}")


def _os_remito_entrega_pdf_path(record: dict[str, Any]) -> str:
    base_pdf = str((record or {}).get("pdf_path") or "").strip()
    if base_pdf:
        folder = os.path.dirname(base_pdf)
    else:
        folder = os.path.dirname(_os_pdf_path(record, None))
    if not folder:
        folder = _carpeta_os()
    os.makedirs(folder, exist_ok=True)
    _year, _month, ymd = _parse_date_for_path(str((record or {}).get("fecha") or _today_str()))
    fname = f"RemitoEntrega_{_sanitize_name((record or {}).get('numero'))}_{_sanitize_name(_os_cliente_base_name(record) or 'SIN_CLIENTE')}_{ymd}.pdf"
    return os.path.join(folder, fname)


def _os_register_remito_entrega_pdf(self, record: dict[str, Any], path: str) -> None:
    try:
        from gv_core_shared_files import register_generated_file
        register_generated_file(
            self,
            file_path=path,
            kind="pdf",
            tipo_documento="REMITO DE ENTREGA OS",
            tipo_carpeta=OS_FOLDER_NAME,
            coleccion_origen=OS_COLLECTION,
            entidad=str(record.get("cliente") or ""),
            entidad_tipo="cliente",
            fecha_documento=str(record.get("fecha") or ""),
            numero_documento=str(record.get("numero") or ""),
            metadata_extra={"uid": record.get("uid", ""), "origen": "ORDEN_SERVICIO", "items": len(record.get("repuestos") or [])},
        )
    except Exception:
        pass


def _os_make_remito_entrega_pdf(self, record: dict[str, Any], path: str) -> str:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image

    def esc(s: Any) -> str:
        return str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    styles = getSampleStyleSheet()
    normal = ParagraphStyle("OSRemNormal", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=11)
    small = ParagraphStyle("OSRemSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10)
    bold = ParagraphStyle("OSRemBold", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10, leading=12)

    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc = SimpleDocTemplate(path, pagesize=A4, rightMargin=14 * mm, leftMargin=14 * mm, topMargin=12 * mm, bottomMargin=14 * mm)
    story: list[Any] = []
    logo_cell: Any = ""
    try:
        logo_path = _cfg_value("ruta_recurso", lambda x: os.path.join(_base_dir(), x))(_cfg_value("LOGO_ARCHIVO", "logo_varitambo.png"))
        if logo_path and os.path.exists(logo_path):
            logo_cell = Image(logo_path, width=48 * mm, height=15 * mm, kind="proportional")
    except Exception:
        logo_cell = ""
    empresa_nombre = _cfg_value("EMPRESA_NOMBRE", "VARITAMBO")
    empresa_lineas = list(_cfg_value("EMPRESA_LINEAS", []))
    if not empresa_lineas:
        empresa_lineas = [
            "Titular: José M. Meinardi",
            "CUIT: 20-40572762-6",
            "Dirección: Mitre 143, Las Varillas; Córdoba",
            "Tel: 351-8107237 / 353-5668395",
            "Email: varitambojosemeinardi@gmail.com",
        ]
    empresa_txt = f"<b>{esc(empresa_nombre)}</b><br/>" + "<br/>".join(esc(x) for x in empresa_lineas)
    header = Table([[logo_cell, Paragraph(empresa_txt, normal), Paragraph(f"<b>REMITO DE ENTREGA</b><br/><br/>Origen: Orden de servicio {esc(record.get('numero'))}<br/>Fecha: {esc(_today_str())}<br/>Estado OS: {esc(_os_estado_normalizar(record.get('estado')))}", normal)]], colWidths=[52 * mm, 82 * mm, 48 * mm])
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
        [Paragraph("<b>Cliente</b>", small), Paragraph(esc(record.get("cliente", "")), small), Paragraph("<b>Teléfono</b>", small), Paragraph(esc(record.get("telefono", "")), small)],
        [Paragraph("<b>Domicilio</b>", small), Paragraph(esc(record.get("domicilio", "")), small), Paragraph("<b>Localidad</b>", small), Paragraph(esc(record.get("localidad", "")), small)],
        [Paragraph("<b>Equipo / marca</b>", small), Paragraph(esc(record.get("equipo_marca", "")), small), Paragraph("<b>Tambo N°</b>", small), Paragraph(esc(record.get("tambo_numero", "")), small)],
    ]
    t_datos = Table(datos, colWidths=[34 * mm, 58 * mm, 32 * mm, 58 * mm])
    t_datos.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
        ("BACKGROUND", (2, 0), (2, -1), colors.whitesmoke),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(Paragraph("<b>Datos de entrega</b>", bold))
    story.append(t_datos)
    story.append(Spacer(1, 8))
    rows = [[Paragraph("<b>Código</b>", small), Paragraph("<b>Descripción</b>", small), Paragraph("<b>Cantidad</b>", small)]]
    for rep in list(record.get("repuestos") or []):
        if not isinstance(rep, dict):
            continue
        rows.append([
            Paragraph(esc(rep.get("codigo", "")), small),
            Paragraph(esc(rep.get("descripcion", "")), small),
            Paragraph(_fmt_money(rep.get("cantidad", 0)), small),
        ])
    if len(rows) == 1:
        rows.append(["", Paragraph("Sin repuestos cargados", small), ""])
    t_rep = Table(rows, colWidths=[30 * mm, 122 * mm, 30 * mm], repeatRows=1)
    t_rep.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("ALIGN", (2, 1), (2, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(Paragraph("<b>Repuestos / materiales entregados</b>", bold))
    story.append(t_rep)
    story.append(Spacer(1, 8))
    detalle = esc(str(record.get("detalle_mano_obra") or "-")).replace("\n", "<br/>")
    obs = esc(str(record.get("observaciones") or "-")).replace("\n", "<br/>")
    box = Table([
        [Paragraph("<b>Trabajo realizado / mano de obra</b>", small)],
        [Paragraph(detalle, normal)],
        [Paragraph("<b>Observaciones</b>", small)],
        [Paragraph(obs, normal)],
    ], colWidths=[182 * mm])
    box.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("BACKGROUND", (0, 2), (-1, 2), colors.whitesmoke),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(box)
    story.append(Spacer(1, 16))
    story.append(Paragraph("Recibí conforme: __________________________________________", normal))
    story.append(Spacer(1, 10))
    story.append(Paragraph("Aclaración / DNI: _________________________________________", normal))
    doc.build(story)
    return path


def _os_hist_generar_remito_entrega(self) -> None:
    record = _os_hist_selected_record(self)
    if not record:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una orden para generar el remito de entrega.", parent=getattr(self, "os_tab_frame", None))
        return
    uid = str(record.get("uid") or "").strip()
    real = _os_find_current_record_by_uid_in_data(self, uid) or record
    try:
        path = _os_remito_entrega_pdf_path(real)
        _os_make_remito_entrega_pdf(self, real, path)
        _os_register_remito_entrega_pdf(self, real, path)
        _os_add_conversion(self, real, "REMITO_ENTREGA_PDF", "Remito de entrega PDF generado desde la orden.", pdf_path=path)
        messagebox.showinfo("Órdenes de servicio", f"Remito de entrega generado correctamente.\n\n{path}", parent=getattr(self, "os_tab_frame", None))
        try:
            _open_path(path)
        except Exception:
            pass
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo generar el remito de entrega.\n\n{type(exc).__name__}: {exc}")

def _os_login_ok(self) -> bool:
    try:
        return bool(getattr(self, "_pro12a_login_ok", False))
    except Exception:
        return False


def _os_debe_diferir_prelogin(self) -> bool:
    """Evita armar/cargar Órdenes de servicio antes del login.

    El módulo de órdenes puede leer persistencia y crear grillas grandes. Si se
    ejecuta durante el armado inicial de Tkinter puede trabar el splash antes de
    mostrar usuario/contraseña.
    """
    try:
        if bool(getattr(self, "_pro15b_defer_startup_calls", False)):
            return True
    except Exception:
        pass
    try:
        if _os_login_ok(self):
            return False
    except Exception:
        pass
    try:
        if hasattr(self, "_pro12a_login_inicial"):
            return True
    except Exception:
        pass
    return False


def _os_programar_creacion_post_login(self, delay: int = 260) -> None:
    try:
        if getattr(self, "os_tab_frame", None) is not None:
            return
    except Exception:
        pass
    if not _os_login_ok(self):
        try:
            self._ordenes_servicio_defer_prelogin = True
        except Exception:
            pass
        return

    def _crear():
        try:
            _os_crear_tab(self, force=True)
        except Exception as exc:
            try:
                print(f"[ORDENES SERVICIO] No se pudo crear pestaña post-login: {exc}")
            except Exception:
                pass

    try:
        self.after(int(delay), _crear)
    except Exception:
        _crear()


# ---------------------------------------------------------------------------
# Persistencia
# ---------------------------------------------------------------------------

def _os_load_data(self) -> dict[str, Any]:
    loader = getattr(self, f"_repo_load_{OS_COLLECTION}", None)
    if callable(loader):
        try:
            return _shape_os_data(loader())
        except Exception:
            pass
    generic = getattr(self, "_repo_load_collection", None)
    if callable(generic):
        try:
            return _shape_os_data(generic(OS_COLLECTION, _deepcopy(OS_DEFAULT_DATA)))
        except Exception:
            pass
    return _shape_os_data(_json_load(_archivo_os(), _deepcopy(OS_DEFAULT_DATA)))


def _os_save_data(self) -> None:
    payload = _shape_os_data(getattr(self, "ordenes_servicio", None))
    setattr(self, "ordenes_servicio", payload)
    saver = getattr(self, f"_repo_save_{OS_COLLECTION}", None)
    if callable(saver):
        saver(payload)
        return
    generic = getattr(self, "_repo_save_collection", None)
    if callable(generic):
        try:
            generic(OS_COLLECTION, payload)
            return
        except Exception:
            pass
    _json_save(_archivo_os(), payload)


def _os_ensure_data(self) -> dict[str, Any]:
    data = getattr(self, "ordenes_servicio", None)
    if not isinstance(data, dict):
        data = _os_load_data(self)
        setattr(self, "ordenes_servicio", data)
    return _shape_os_data(data)


# ---------------------------------------------------------------------------
# Cliente / formulario
# ---------------------------------------------------------------------------

def _os_cliente_display(c: dict[str, Any]) -> str:
    nombre = str(c.get("nombre") or c.get("razon_social") or "").strip()
    cuit = str(c.get("cuit") or "").strip()
    return f"{nombre} | CUIT: {cuit}" if cuit else nombre


def _os_refresh_cliente_values(self) -> None:
    vals = []
    try:
        for c in list(getattr(self, "clientes", []) or []):
            if isinstance(c, dict):
                disp = _os_cliente_display(c)
                if disp:
                    vals.append(disp)
    except Exception:
        pass
    try:
        if hasattr(self, "os_cliente_combo"):
            self.os_cliente_combo["values"] = vals
    except Exception:
        pass
    try:
        # V118ZX: el Historial de órdenes usa una lista desplegable editable
        # como buscador de clientes. Guardamos la lista completa para poder
        # filtrar las opciones mientras el usuario escribe sin tocar la lista
        # principal de clientes del formulario de orden.
        self.os_hist_cliente_values = list(vals)
    except Exception:
        pass
    try:
        if hasattr(self, "os_hist_cliente_combo"):
            current = ""
            try:
                current = str(getattr(self, "os_hist_cliente_var", tk.StringVar()).get() or "")
            except Exception:
                current = ""
            self.os_hist_cliente_combo["values"] = _os_hist_cliente_combo_values(self, current)
    except Exception:
        pass
    try:
        if hasattr(self, "os_hist_cliente_listbox"):
            _os_hist_cliente_listbox_refrescar(self)
    except Exception:
        pass


def _os_hist_cliente_listbox_refrescar(self) -> None:
    """V_FIX_UI_PROFESIONAL: llena el panel de clientes de la izquierda,
    filtrado por lo que se escriba en el buscador de ese panel."""
    lb = getattr(self, "os_hist_cliente_listbox", None)
    if lb is None:
        return
    texto = ""
    try:
        texto = str(self.os_hist_cliente_buscar_var.get() or "")
    except Exception:
        texto = ""
    valores = [v for v in _os_hist_cliente_combo_values(self, texto) if str(v or "").strip()]
    try:
        lb.delete(0, "end")
        for v in valores:
            lb.insert("end", v)
    except Exception:
        pass


def _os_hist_cliente_listbox_on_select(self, event=None) -> None:
    lb = getattr(self, "os_hist_cliente_listbox", None)
    if lb is None:
        return
    try:
        sel = lb.curselection()
        if not sel:
            return
        valor = lb.get(sel[0])
    except Exception:
        return
    try:
        self.os_hist_cliente_var.set(valor)
    except Exception:
        pass
    try:
        _os_hist_refresh(self)
    except Exception:
        pass


def _os_hist_cliente_combo_values(self, texto: str = "") -> list[str]:
    vals = list(getattr(self, "os_hist_cliente_values", []) or [])
    needle = str(texto or "").strip().casefold()
    if not needle:
        return [""] + vals
    out = []
    for val in vals:
        full = str(val or "")
        base = full.split("| CUIT:", 1)[0].strip()
        cuit = re.sub(r"\D+", "", full)
        n_digits = re.sub(r"\D+", "", needle)
        if needle in full.casefold() or needle in base.casefold() or (n_digits and n_digits in cuit):
            out.append(full)
    return [""] + out


def _os_hist_cliente_filter_match(record: dict[str, Any], filtro: str) -> bool:
    filtro = str(filtro or "").strip()
    if not filtro:
        return True
    rec_cli = str((record or {}).get("cliente") or "").strip()
    if not rec_cli:
        return False
    filtro_base = filtro.split("| CUIT:", 1)[0].strip().casefold()
    rec_base = _os_cliente_base_name(record).strip().casefold()
    filtro_cuit = ""
    rec_cuit = ""
    m = re.search(r"CUIT:\s*(.*)$", filtro, re.I)
    if m:
        filtro_cuit = re.sub(r"\D+", "", m.group(1) or "")
    m2 = re.search(r"CUIT:\s*(.*)$", rec_cli, re.I)
    if m2:
        rec_cuit = re.sub(r"\D+", "", m2.group(1) or "")
    if filtro_cuit and rec_cuit and filtro_cuit == rec_cuit:
        return True
    if filtro_base and rec_base:
        return filtro_base == rec_base or filtro_base in rec_base or rec_base in filtro_base
    return str(filtro).casefold() in rec_cli.casefold()


def _os_hist_on_cliente_keyrelease(self, event=None) -> None:
    try:
        txt = str(self.os_hist_cliente_var.get() or "")
    except Exception:
        txt = ""
    try:
        if hasattr(self, "os_hist_cliente_combo"):
            self.os_hist_cliente_combo["values"] = _os_hist_cliente_combo_values(self, txt)
    except Exception:
        pass
    try:
        _os_hist_refresh(self)
    except Exception:
        pass


def _os_hist_clear_cliente_filter(self) -> None:
    try:
        self.os_hist_cliente_var.set("")
    except Exception:
        pass
    try:
        if hasattr(self, "os_hist_cliente_combo"):
            self.os_hist_cliente_combo["values"] = _os_hist_cliente_combo_values(self, "")
    except Exception:
        pass
    try:
        _os_hist_refresh(self)
    except Exception:
        pass




def _os_cliente_buscar(self, event=None) -> None:
    try:
        txt = str(self.os_vars["cliente"].get() or "").strip().casefold()
    except Exception:
        txt = ""
    vals = []
    try:
        for c in list(getattr(self, "clientes", []) or []):
            disp = _os_cliente_display(c)
            if not txt or txt in disp.casefold():
                vals.append(disp)
        if hasattr(self, "os_cliente_combo"):
            self.os_cliente_combo["values"] = vals
    except Exception:
        pass


def _os_guardar_cliente_desde_form(self) -> None:
    try:
        nombre = str(self.os_vars["cliente"].get() or "").split("|",1)[0].strip()
        if not nombre:
            return

        cli = _os_find_cliente(self, nombre)
        if not cli:
            cli = {"nombre": nombre}
            if not hasattr(self, "clientes") or self.clientes is None:
                self.clientes = []
            self.clientes.append(cli)

        memoria = dict(cli.get("_os_memoria") or {})

        campos = [
            "domicilio",
            "codigo_postal",
            "localidad",
            "telefono",
            "provincia",
            "ubicacion_tambo",
            "tambo_numero",
            "equipo_marca",
            "tipo_bomba",
            "unidades_ordeno",
            "tipo_pulsado",
            "dia_hora",
            "usina_remitente",
            "caracteristicas_unidades",
        ]

        for campo in campos:
            try:
                valor = str(self.os_vars[campo].get() or "").strip()
            except Exception:
                valor = ""
            if valor:
                memoria[campo] = valor

        cli["_os_memoria"] = memoria
        cli["nombre"] = nombre

        # Compatibilidad con datos generales
        cli["telefono"] = memoria.get("telefono", "")
        cli["localidad"] = memoria.get("localidad", "")
        cli["provincia"] = memoria.get("provincia", "")
        cli["direccion"] = memoria.get("domicilio", "")
        cli["domicilio"] = memoria.get("domicilio", "")
        cli["codigo_postal"] = memoria.get("codigo_postal", "")

        try:
            if hasattr(self, "_save_data"):
                self._save_data("clientes")
        except Exception:
            pass

        _os_refresh_cliente_values(self)
    except Exception:
        pass


def _os_find_cliente(self, display: str) -> dict[str, Any] | None:
    txt = str(display or "").strip()
    if not txt:
        return None
    nombre_txt = txt.split("|", 1)[0].strip().lower()
    cuit_txt = ""
    m = re.search(r"CUIT:\s*(.*)$", txt, re.I)
    if m:
        cuit_txt = re.sub(r"\D+", "", m.group(1) or "")
    for c in list(getattr(self, "clientes", []) or []):
        if not isinstance(c, dict):
            continue
        disp = _os_cliente_display(c)
        if disp == txt:
            return c
        cuit = re.sub(r"\D+", "", str(c.get("cuit") or ""))
        nombre = str(c.get("nombre") or c.get("razon_social") or "").strip().lower()
        if cuit_txt and cuit == cuit_txt:
            return c
        if nombre_txt and nombre == nombre_txt:
            return c
    return None


def _os_on_cliente_selected(self, event=None) -> None:
    try:
        cliente = _os_find_cliente(self, self.os_vars["cliente"].get())
        if not cliente:
            return

        memoria = dict(cliente.get("_os_memoria") or {})

        mapping = {
            "domicilio": ("domicilio", "direccion"),
            "codigo_postal": ("codigo_postal", "cp", "cod_postal"),
            "localidad": ("localidad",),
            "telefono": ("telefono", "tel"),
            "provincia": ("provincia",),
            "ubicacion_tambo": ("ubicacion_tambo",),
            "tambo_numero": ("tambo_numero",),
            "equipo_marca": ("equipo_marca",),
            "tipo_bomba": ("tipo_bomba",),
            "unidades_ordeno": ("unidades_ordeno",),
            "tipo_pulsado": ("tipo_pulsado",),
            "dia_hora": ("dia_hora",),
            "usina_remitente": ("usina_remitente",),
            "caracteristicas_unidades": ("caracteristicas_unidades",),
        }

        for target, keys in mapping.items():
            for key in keys:
                value = str(memoria.get(key) or cliente.get(key) or "").strip()
                if value:
                    try:
                        self.os_vars[target].set(value)
                    except Exception:
                        pass
                    break
    except Exception:
        pass

# ---------------------------------------------------------------------------
# Impacto automático en Resúmenes de cuenta / Cuenta corriente
# ---------------------------------------------------------------------------

def _os_solo_digitos(value: Any) -> str:
    return re.sub(r"\D+", "", str(value or ""))


def _os_cliente_key_for_record(self, cliente: dict[str, Any] | None, *, ensure: bool = True) -> tuple[str, bool]:
    """Devuelve la clave estable que usa Resúmenes para el cliente."""
    if not isinstance(cliente, dict):
        return "", False
    before_uid = str(cliente.get("_uid") or "").strip()
    key = ""
    try:
        fn = getattr(self, "_cli_key_for_record", None)
        if callable(fn):
            key = str(fn(cliente, ensure=ensure) or "").strip()
    except Exception:
        key = ""
    if not key:
        key = _os_solo_digitos(cliente.get("cuit"))
    if not key:
        uid = str(cliente.get("_uid") or "").strip()
        if not uid and ensure:
            uid = f"cli_{uuid.uuid4().hex}"
            try:
                cliente["_uid"] = uid
            except Exception:
                pass
        key = uid
    after_uid = str(cliente.get("_uid") or "").strip()
    return str(key or "").strip(), bool(after_uid and after_uid != before_uid)


def _os_resumen_cliente_key(self, record: dict[str, Any]) -> tuple[str, dict[str, Any] | None, bool]:
    cliente_txt = str((record or {}).get("cliente") or "").strip()
    if not cliente_txt:
        return "", None, False
    try:
        fn = getattr(self, "_cuit_from_combo", None)
        if callable(fn):
            key = str(fn(cliente_txt) or "").strip()
            if key:
                return key, _os_find_cliente(self, cliente_txt), False
    except Exception:
        pass
    cli = _os_find_cliente(self, cliente_txt)
    key, clientes_changed = _os_cliente_key_for_record(self, cli, ensure=True)
    return key, cli, clientes_changed


def _os_res_get_obj_for_key(self, cliente_key: str) -> dict[str, Any]:
    key = str(cliente_key or "").strip()
    if not key:
        raise ValueError("Cliente inválido para resumen de cuenta.")
    try:
        fn = getattr(self, "_res_get_obj", None)
        if callable(fn):
            return fn(key)
    except Exception:
        pass
    if not isinstance(getattr(self, "resumenes", None), dict):
        setattr(self, "resumenes", {})
    self.resumenes.setdefault("_meta", {}).setdefault("next_stmt_num", 1)
    self.resumenes.setdefault("_meta", {}).setdefault("next_item_id", 1)
    self.resumenes.setdefault("clientes", {})
    obj = self.resumenes["clientes"].setdefault(key, {"saldo_base": 0.0, "iva_pct": 0.0, "items": [], "stmts": []})
    obj.setdefault("saldo_base", 0.0)
    obj.setdefault("iva_pct", 0.0)
    obj.setdefault("items", [])
    obj.setdefault("stmts", [])
    return obj


def _os_ctacte_item_es_orden(it: dict[str, Any], uid: str) -> bool:
    if not isinstance(it, dict):
        return False
    uid = str(uid or "").strip()
    if not uid:
        return False
    for key in ("origen_orden_servicio_uid", "orden_servicio_uid", "os_uid"):
        if str(it.get(key) or "").strip() == uid:
            return True
    return bool(it.get("auto_orden_servicio")) and str(it.get("uid") or "").strip() == uid


def _os_ctacte_find_linked_items(self, uid: str) -> list[dict[str, Any]]:
    found: list[dict[str, Any]] = []
    root = getattr(self, "resumenes", {}) or {}
    clientes = root.get("clientes", {}) if isinstance(root, dict) else {}
    if not isinstance(clientes, dict):
        return found
    for cliente_key, obj in list(clientes.items()):
        if not isinstance(obj, dict):
            continue
        items = obj.get("items", [])
        if not isinstance(items, list):
            continue
        for idx, it in enumerate(list(items)):
            if _os_ctacte_item_es_orden(it, uid):
                found.append({"cliente_key": str(cliente_key), "obj": obj, "items": items, "index": idx, "item": it})
    return found


def _os_ctacte_item_bloqueado(it: dict[str, Any]) -> bool:
    try:
        if it.get("paid", False):
            return True
        stmt = it.get("stmt_num", None)
        return stmt is not None and str(stmt).strip() != ""
    except Exception:
        return False


def _os_ctacte_next_item_id(self) -> int:
    if not isinstance(getattr(self, "resumenes", None), dict):
        setattr(self, "resumenes", {})
    meta = self.resumenes.setdefault("_meta", {})
    meta.setdefault("next_item_id", 1)
    try:
        iid = int(meta.get("next_item_id", 1) or 1)
    except Exception:
        iid = 1
    meta["next_item_id"] = iid + 1
    return iid


def _os_ctacte_payload_for_record(record: dict[str, Any], item_id: int, previous: dict[str, Any] | None = None) -> dict[str, Any]:
    previous = previous if isinstance(previous, dict) else {}
    numero = str(record.get("numero") or "").strip()
    orden_label = f"Orden de servicio {numero}".strip() if numero else "Orden de servicio"
    base = float(record.get("importe", 0.0) or 0.0)
    iva_pct = float(record.get("iva_pct", 0.0) or 0.0)
    total = float(record.get("total", base + (base * iva_pct / 100.0)) or 0.0)
    return {
        "id": int(item_id),
        "orden": orden_label,
        "factura": "",
        "fecha": str(record.get("fecha") or _today_str()),
        "monto": float(base),
        "iva_pct": float(iva_pct),
        "paid": bool(previous.get("paid", False)),
        "stmt_num": previous.get("stmt_num", None),
        "auto_orden_servicio": True,
        "origen_tipo": "ORDEN_SERVICIO",
        "origen_orden_servicio_uid": str(record.get("uid") or ""),
        "origen_orden_servicio_numero": numero,
        "total_orden_servicio": float(total),
        "pdf_path": str(record.get("pdf_path") or ""),
        "created_at": str(previous.get("created_at") or _now_iso()),
        "updated_at": _now_iso(),
    }


def _os_ctacte_sync_record(self, record: dict[str, Any]) -> dict[str, Any]:
    result = {"changed": False, "applied": False, "removed": 0, "item_id": 0, "cliente_key": "", "clientes_changed": False, "warnings": [], "skipped_manual": False}
    uid = str((record or {}).get("uid") or "").strip()
    if not uid:
        result["warnings"].append("Cuenta corriente: orden sin UID; no se registró en resumen.")
        return result

    if _os_no_afectar_cuenta_corriente(record):
        linked = _os_ctacte_find_linked_items(self, uid)
        removed_keys: list[str] = []
        for loc in reversed(linked):
            it = loc.get("item") or {}
            if _os_ctacte_item_bloqueado(it):
                result["warnings"].append(
                    f"Cuenta corriente: la orden {record.get('numero','')} está marcada para no impactar, "
                    "pero tenía un cargo ya incluido en resumen/pago; revisarlo manualmente."
                )
                continue
            try:
                loc["items"].pop(int(loc["index"]))
                result["removed"] += 1
                result["changed"] = True
                ck = str(loc.get("cliente_key") or "").strip()
                if ck and ck not in removed_keys:
                    removed_keys.append(ck)
            except Exception:
                pass
        result["cliente_key"] = removed_keys[0] if removed_keys else ""
        result["skipped_manual"] = True
        estado = "NO_AFECTA_MANUAL"
        if result["warnings"]:
            estado = "NO_AFECTA_MANUAL_REVISAR"
        record["cuenta_corriente"] = {
            "aplicado": False,
            "cliente_key": result["cliente_key"],
            "item_id": 0,
            "estado": estado,
            "no_afectar_manual": True,
            "removed": int(result["removed"] or 0),
            "warnings": list(result["warnings"]),
        }
        return result

    cliente_key, cliente, clientes_changed = _os_resumen_cliente_key(self, record)
    result["cliente_key"] = cliente_key
    result["clientes_changed"] = bool(clientes_changed)
    if not cliente_key:
        result["warnings"].append("Cuenta corriente: el cliente no está cargado en Clientes; no se pudo registrar en resumen.")
        record["cuenta_corriente"] = {"aplicado": False, "cliente_key": "", "item_id": 0, "estado": "SIN_CLIENTE", "warnings": list(result["warnings"])}
        return result

    base = float((record or {}).get("importe", 0.0) or 0.0)
    total = float((record or {}).get("total", 0.0) or 0.0)
    linked = _os_ctacte_find_linked_items(self, uid)

    if abs(base) <= 0.0000001 and abs(total) <= 0.0000001:
        for loc in reversed(linked):
            it = loc.get("item") or {}
            if _os_ctacte_item_bloqueado(it):
                result["warnings"].append(f"Cuenta corriente: el cargo de la orden {record.get('numero','')} ya estaba en un resumen/pago; no se eliminó automáticamente.")
                continue
            try:
                loc["items"].pop(int(loc["index"]))
                result["removed"] += 1
                result["changed"] = True
            except Exception:
                pass
        record["cuenta_corriente"] = {"aplicado": False, "cliente_key": cliente_key, "item_id": 0, "estado": "SIN_IMPORTE", "warnings": list(result["warnings"])}
        return result

    target_loc = None
    for loc in linked:
        if str(loc.get("cliente_key") or "") == str(cliente_key):
            target_loc = loc
            break

    for loc in reversed(linked):
        if loc is target_loc:
            continue
        old_item = loc.get("item") or {}
        if _os_ctacte_item_bloqueado(old_item):
            result["warnings"].append(f"Cuenta corriente: la orden {record.get('numero','')} tenía un cargo en otro cliente ya incluido en resumen/pago; revisarlo manualmente.")
            continue
        try:
            loc["items"].pop(int(loc["index"]))
            result["removed"] += 1
            result["changed"] = True
        except Exception:
            pass

    obj = _os_res_get_obj_for_key(self, cliente_key)
    obj.setdefault("items", [])
    if target_loc is not None:
        old_item = target_loc.get("item") or {}
        item_id = int(old_item.get("id", 0) or 0) or _os_ctacte_next_item_id(self)
        new_item = _os_ctacte_payload_for_record(record, item_id, old_item)
        try:
            target_loc["items"][int(target_loc["index"])] = new_item
        except Exception:
            obj["items"].append(new_item)
        result["item_id"] = int(item_id)
        result["changed"] = True
    else:
        item_id = _os_ctacte_next_item_id(self)
        new_item = _os_ctacte_payload_for_record(record, item_id, None)
        obj["items"].append(new_item)
        result["item_id"] = int(item_id)
        result["changed"] = True

    result["applied"] = True
    record["cuenta_corriente"] = {
        "aplicado": True,
        "cliente_key": cliente_key,
        "item_id": int(result["item_id"] or 0),
        "estado": "ACTUALIZADO" if target_loc is not None else "CREADO",
        "monto": float(base),
        "iva_pct": float(record.get("iva_pct", 0.0) or 0.0),
        "total": float(total),
        "warnings": list(result["warnings"]),
    }
    return result


def _os_ctacte_remove_record(self, record: dict[str, Any]) -> dict[str, Any]:
    result = {"changed": False, "removed": 0, "warnings": []}
    uid = str((record or {}).get("uid") or "").strip()
    numero = str((record or {}).get("numero") or "").strip()
    if not uid:
        return result
    for loc in reversed(_os_ctacte_find_linked_items(self, uid)):
        it = loc.get("item") or {}
        if _os_ctacte_item_bloqueado(it):
            result["warnings"].append(f"Cuenta corriente: el cargo de {numero or uid} ya estaba incluido en un resumen/pago; no se eliminó automáticamente.")
            continue
        try:
            loc["items"].pop(int(loc["index"]))
            result["removed"] += 1
            result["changed"] = True
        except Exception:
            pass
    return result


def _os_refresh_resumen_views(self, cliente_key: str = "") -> None:
    try:
        current = str(getattr(self, "res_sel_norm", "") or "").strip()
        key = str(cliente_key or "").strip()
        if not key or current == key:
            fn = getattr(self, "_res_refresh_all", None)
            if callable(fn):
                if hasattr(self, "after_idle"):
                    try:
                        self.after_idle(fn)
                        return
                    except Exception:
                        pass
                fn()
    except Exception:
        pass


def _os_form_reset(self) -> None:
    try:
        for key, _label in _OS_FORM_FIELDS:
            self.os_vars[key].set("")
        try:
            self.os_vars["numero"].set("")
        except Exception:
            pass
        try:
            self.os_vars["estado"].set(OS_ESTADO_DEFAULT)
        except Exception:
            pass
        try:
            self.os_vars["garantia_estado"].set(OS_GARANTIA_DEFAULT)
            self.os_vars["garantia_referencia"].set("")
            self.os_vars["garantia_observaciones"].set("")
        except Exception:
            pass
        try:
            if hasattr(self, "os_no_afectar_ctacte_var"):
                self.os_no_afectar_ctacte_var.set(False)
        except Exception:
            pass
        self.os_vars["fecha"].set(_today_str())
        self.os_vars["iva_pct"].set("21")
        self.os_vars["mano_obra_precio"].set("0")
        self.os_repuestos = []
        try:
            self.os_adjuntos = []
            _os_adjuntos_refresh(self)
        except Exception:
            pass
        self.os_detalle_mano_obra_text.delete("1.0", "end")
        self.os_observaciones_text.delete("1.0", "end")
        self.os_record_uid = ""
        try:
            _os_repuesto_limpiar_estado_autodesc(self)
        except Exception:
            pass
        _os_repuestos_refresh(self)
        _os_recalcular_totales(self)
        _os_update_edit_mode(self)
    except Exception:
        pass


def _os_current_record_by_uid(self, uid: Any = None) -> dict[str, Any] | None:
    try:
        target = str(uid if uid is not None else getattr(self, "os_record_uid", "") or "").strip()
        if not target:
            return None
        data = _os_ensure_data(self)
        for row in list(data.get("items") or []):
            if str(row.get("uid") or "") == target:
                return row
    except Exception:
        pass
    return None


def _os_update_edit_mode(self) -> None:
    """Actualiza el indicador visual de nueva orden / edición."""
    try:
        var = getattr(self, "os_modo_var", None)
        if var is None:
            return
        record = _os_current_record_by_uid(self)
        if record:
            numero = str(record.get("numero") or "").strip() or "sin número"
            cliente = str(record.get("cliente") or "").split("|", 1)[0].strip()
            txt = f"Modo edición: {numero}"
            estado = _os_estado_normalizar(record.get("estado"))
            if estado:
                txt += f" | {estado}"
            if cliente:
                txt += f" - {cliente}"
            var.set(txt)
        else:
            var.set("Modo nueva orden")
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Repuestos / totales
# ---------------------------------------------------------------------------

def _os_norm_codigo(value: Any) -> str:
    txt = str(value or "").strip()
    if not txt:
        return ""
    try:
        f = float(txt.replace(",", "."))
        if abs(f - int(f)) < 1e-9:
            return str(int(f))
    except Exception:
        pass
    return txt


def _os_buscar_producto_por_codigo(self, codigo: str) -> dict[str, Any] | None:
    codigo_norm = _os_norm_codigo(codigo).casefold()
    if not codigo_norm:
        return None

    # Si Facturación ya instaló su buscador, reutilizarlo para mantener una sola lógica.
    try:
        fn = getattr(self, "_fact_buscar_producto_por_codigo", None)
        if callable(fn):
            prod = fn(codigo)
            if isinstance(prod, dict):
                return prod
    except Exception:
        pass

    root = getattr(self, "productos", {}) or {}
    if isinstance(root, dict):
        items = list(root.get("items", []) or [])
    elif isinstance(root, list):
        items = list(root or [])
    else:
        items = []

    for item in items:
        if not isinstance(item, dict):
            continue
        posibles = (
            item.get("codigo_interno", ""),
            item.get("codigo", ""),
            item.get("codigo_barras", ""),
        )
        for raw in posibles:
            if _os_norm_codigo(raw).casefold() == codigo_norm:
                return item
    return None




# ---------------------------------------------------------------------------
# Impacto en stock
# ---------------------------------------------------------------------------

def _os_stock_origin_id(uid: Any, idx: int | None = None) -> str:
    base = str(uid or "").strip()
    if not base:
        return ""
    return f"{base}:{idx}" if idx is not None else base


def _os_stock_find_producto(self, repuesto: dict[str, Any]) -> dict[str, Any] | None:
    """Busca producto para descontar stock.

    Para stock se prioriza el código. Si el código existe en Productos, se descuenta.
    Si el código no existe, no se descuenta y el repuesto queda solamente como texto
    en la orden de servicio.
    """
    codigo = str((repuesto or {}).get("codigo") or "").strip()
    if not codigo:
        return None
    if callable(_svc_producto_buscar_para_stock):
        try:
            prod = _svc_producto_buscar_para_stock(self, codigo=codigo, descripcion="")
            if isinstance(prod, dict):
                return prod
        except Exception:
            pass
    return _os_buscar_producto_por_codigo(self, codigo)


def _os_stock_producto_id(prod: dict[str, Any] | None) -> int:
    if not isinstance(prod, dict):
        return 0
    try:
        return int(prod.get("id") or 0)
    except Exception:
        return 0


def _os_stock_movimiento_es_orden_uid(mov: dict[str, Any], uid: Any) -> bool:
    uid_txt = str(uid or "").strip()
    if not uid_txt or not isinstance(mov, dict):
        return False
    origen_tipo = str(mov.get("origen_tipo", "") or "").strip().upper()
    origen_id = str(mov.get("origen_id", "") or "")
    return origen_tipo == "ORDEN_SERVICIO" and (origen_id == uid_txt or origen_id.startswith(uid_txt + ":"))


def _os_stock_saldo_estimado_sin_orden(self, uid: Any) -> dict[int, float]:
    """Saldo actual simulado revirtiendo primero la orden editada.

    En edición, los movimientos viejos de esa misma orden siguen en memoria hasta
    guardar. Para validar stock no alcanza con mirar el stock actual: primero hay
    que ignorar/revertir esos movimientos y después simular los repuestos nuevos.
    """
    saldos: dict[int, float] = {}
    root: dict[str, Any] = {}
    if callable(_svc_stock_ensure_root):
        try:
            root = _svc_stock_ensure_root(self)
        except Exception:
            root = {}
    if not isinstance(root, dict):
        root = {}
    if not root:
        raw_root = getattr(self, "stock_movimientos", {})
        if isinstance(raw_root, dict):
            root = raw_root
    for mov in list(root.get("movs", []) or []):
        if not isinstance(mov, dict):
            continue
        if _os_stock_movimiento_es_orden_uid(mov, uid):
            continue
        pid = _os_stock_producto_id({"id": mov.get("producto_id")})
        if pid <= 0:
            continue
        saldos[pid] = _safe_float(saldos.get(pid, 0.0)) + _safe_float(mov.get("cantidad", 0))
    return saldos


def _os_stock_precheck_insuficiente(self, record: dict[str, Any]) -> list[dict[str, Any]]:
    """Detecta repuestos que dejarían el stock en negativo antes de guardar.

    Solo controla repuestos con código cargado y encontrado en Productos. Los
    códigos inexistentes se siguen manejando como aviso normal del sincronizado de
    stock, sin bloquear la orden.
    """
    uid = str((record or {}).get("uid") or "").strip()
    saldos = _os_stock_saldo_estimado_sin_orden(self, uid)
    avisos: list[dict[str, Any]] = []
    repuestos = list((record or {}).get("repuestos") or [])
    for idx, rep in enumerate(repuestos, start=1):
        if not isinstance(rep, dict):
            continue
        codigo = str(rep.get("codigo") or "").strip()
        if not codigo:
            continue
        qty = _safe_float(rep.get("cantidad", 0))
        if qty <= 0:
            continue
        prod = _os_stock_find_producto(self, rep)
        if not isinstance(prod, dict):
            continue
        pid = _os_stock_producto_id(prod)
        if pid <= 0:
            continue
        disponible = _safe_float(saldos.get(pid, 0.0))
        final = disponible - qty
        saldos[pid] = final
        if final < -0.000001:
            desc = str(rep.get("descripcion") or prod.get("descripcion") or "").strip()
            avisos.append({
                "item_index": idx,
                "producto_id": pid,
                "codigo": codigo,
                "descripcion": desc,
                "cantidad_solicitada": qty,
                "stock_disponible": disponible,
                "stock_final_estimado": final,
            })
    return avisos


def _os_stock_insuficiente_linea(aviso: dict[str, Any]) -> str:
    codigo = str((aviso or {}).get("codigo") or "").strip()
    desc = str((aviso or {}).get("descripcion") or "").strip()
    nombre = (codigo + (" - " + desc if desc else "")).strip(" -") or "Repuesto"
    return (
        f"{nombre} | solicitado: {_fmt_money((aviso or {}).get('cantidad_solicitada', 0))} | "
        f"disponible: {_fmt_money((aviso or {}).get('stock_disponible', 0))} | "
        f"final estimado: {_fmt_money((aviso or {}).get('stock_final_estimado', 0))}"
    )


def _os_stock_insuficiente_confirmar(self, avisos: list[dict[str, Any]]) -> bool:
    if not avisos:
        return True
    lineas = [_os_stock_insuficiente_linea(a) for a in avisos[:12]]
    if len(avisos) > 12:
        lineas.append(f"... y {len(avisos) - 12} repuesto(s) más.")
    msg = (
        "Hay repuestos de esta orden que dejarían el stock en negativo.\n\n"
        + "\n".join(f"- {x}" for x in lineas)
        + "\n\nSi elegís Sí, la orden se guarda igual y este aviso queda registrado en el historial.\n"
          "Si elegís No, se cancela el guardado para corregir las cantidades o cargar stock."
    )
    return bool(messagebox.askyesno(
        "Stock insuficiente en orden de servicio",
        msg,
        icon="warning",
        parent=getattr(self, "os_tab_frame", None),
    ))


def _os_stock_insuficiente_warnings(avisos: list[dict[str, Any]]) -> list[str]:
    out: list[str] = []
    for aviso in list(avisos or []):
        out.append("STOCK INSUFICIENTE CONFIRMADO: " + _os_stock_insuficiente_linea(aviso))
    return out


def _os_stock_remover_orden(self, uid: Any) -> list[dict[str, Any]]:
    """Quita todos los movimientos de stock vinculados a una orden.

    Se usa antes de volver a guardar una orden modificada. Así se revierte el stock
    anterior y después se aplica el stock nuevo, evitando duplicaciones.
    """
    if not callable(_svc_stock_ensure_root):
        return []
    uid_txt = str(uid or "").strip()
    if not uid_txt:
        return []
    try:
        root = _svc_stock_ensure_root(self)
    except Exception:
        return []
    movs = list(root.get("movs", []) or [])
    restantes: list[dict[str, Any]] = []
    removidos: list[dict[str, Any]] = []
    productos: set[int] = set()
    for mov in movs:
        if not isinstance(mov, dict):
            restantes.append(mov)
            continue
        if _os_stock_movimiento_es_orden_uid(mov, uid_txt):
            removidos.append(copy.deepcopy(mov))
            try:
                productos.add(int(mov.get("producto_id") or 0))
            except Exception:
                pass
            continue
        restantes.append(mov)
    if removidos:
        root["movs"] = restantes
        if callable(_svc_stock_recalcular_producto):
            for pid in productos:
                try:
                    if pid > 0:
                        _svc_stock_recalcular_producto(self, pid)
                except Exception:
                    pass
    return removidos


def _os_stock_sync_record(self, record: dict[str, Any]) -> dict[str, Any]:
    """Aplica stock de la orden de servicio.

    Reglas:
    - Solo descuenta repuestos cuyo código existe en Productos.
    - Descuenta al guardar la orden, no al escribir el código.
    - Si se modifica una orden, primero revierte el stock anterior y luego aplica el nuevo.
    - Regenerar PDF no toca stock.
    """
    warnings: list[str] = []
    applied: list[dict[str, Any]] = []
    stock_insuficiente = list((record or {}).pop("_stock_insuficiente_confirmado", []) or [])
    if stock_insuficiente:
        warnings.extend(_os_stock_insuficiente_warnings(stock_insuficiente))
    uid = str((record or {}).get("uid") or "").strip()
    if not uid:
        warnings.append("Orden sin UID: no se aplicó stock.")
        record["stock"] = {
            "aplicado": False,
            "movimientos": [],
            "warnings": warnings,
            "insuficiente_confirmado": bool(stock_insuficiente),
            "insuficientes": stock_insuficiente,
            "removed_previous": 0,
            "actualizado_at": _now_iso(),
        }
        return {"warnings": warnings, "applied": [], "removed": []}
    if not callable(_svc_stock_agregar_movimiento_operacion):
        warnings.append("Servicio de stock no disponible: no se aplicó stock.")
        record["stock"] = {
            "aplicado": False,
            "movimientos": [],
            "warnings": warnings,
            "insuficiente_confirmado": bool(stock_insuficiente),
            "insuficientes": stock_insuficiente,
            "removed_previous": 0,
            "actualizado_at": _now_iso(),
        }
        return {"warnings": warnings, "applied": [], "removed": []}

    removed = _os_stock_remover_orden(self, uid)
    repuestos = list((record or {}).get("repuestos") or [])
    for idx, rep in enumerate(repuestos, start=1):
        if not isinstance(rep, dict):
            continue
        codigo = str(rep.get("codigo") or "").strip()
        desc = str(rep.get("descripcion") or "").strip()
        qty = _safe_float(rep.get("cantidad", 0))
        if qty <= 0:
            continue
        prod = _os_stock_find_producto(self, rep)
        if not isinstance(prod, dict):
            if codigo:
                warnings.append(f"Repuesto {idx} ({codigo}): no existe en Productos; no se descontó stock.")
            continue
        try:
            mov = _svc_stock_agregar_movimiento_operacion(
                self,
                producto=prod,
                tipo="SALIDA",
                cantidad=qty,
                fecha=str(record.get("fecha") or ""),
                motivo=f"Orden de servicio {record.get('numero', '')} - {record.get('cliente', '')}".strip(),
                obs=desc or codigo,
                origen_tipo="ORDEN_SERVICIO",
                origen_id=_os_stock_origin_id(uid, idx),
            )
            rep["producto_id"] = int(prod.get("id") or 0)
            rep["stock_aplicado"] = True
            rep["stock_mov_id"] = int(mov.get("id") or 0)
            applied.append({
                "item_index": idx,
                "codigo": codigo,
                "descripcion": desc,
                "producto_id": int(prod.get("id") or 0),
                "movimiento_id": int(mov.get("id") or 0),
                "cantidad": qty,
            })
        except Exception as exc:
            warnings.append(f"Repuesto {idx} ({codigo or desc}): no se pudo descontar stock: {exc}")
    record["repuestos"] = repuestos
    record["stock"] = {
        "aplicado": bool(applied),
        "movimientos": applied,
        "warnings": warnings,
        "insuficiente_confirmado": bool(stock_insuficiente),
        "insuficientes": stock_insuficiente,
        "removed_previous": len(removed),
        "actualizado_at": _now_iso(),
    }
    return {"warnings": warnings, "applied": applied, "removed": removed}


def _os_persist_data_stock(self, data: dict[str, Any], *, include_resumenes: bool = False, include_clientes: bool = False) -> None:
    """Persistencia conjunta de orden, stock y, si corresponde, cuenta corriente."""
    payloads = {"ordenes_servicio": data}
    if isinstance(getattr(self, "stock_movimientos", None), dict):
        payloads["stock_movimientos"] = getattr(self, "stock_movimientos")
    if isinstance(getattr(self, "productos", None), dict):
        payloads["productos"] = getattr(self, "productos")
    if include_resumenes and isinstance(getattr(self, "resumenes", None), dict):
        payloads["resumenes"] = getattr(self, "resumenes")
    if include_clientes and isinstance(getattr(self, "clientes", None), list):
        payloads["clientes"] = getattr(self, "clientes")
    if callable(_svc_persist_payloads):
        try:
            _svc_persist_payloads(self, payloads)
            return
        except Exception:
            pass
    save_many = getattr(self, "_repo_save_many", None)
    if callable(save_many):
        try:
            save_many(payloads)
            return
        except Exception:
            pass
    _os_save_data(self)
    try:
        if "stock_movimientos" in payloads:
            saver = getattr(self, "_repo_save_stock_movimientos", None)
            if callable(saver):
                saver(payloads["stock_movimientos"])
        if "productos" in payloads:
            saver = getattr(self, "_repo_save_productos", None)
            if callable(saver):
                saver(payloads["productos"])
        if "resumenes" in payloads:
            saver = getattr(self, "_repo_save_resumenes", None)
            if callable(saver):
                saver(payloads["resumenes"])
            else:
                saver2 = getattr(self, "_save_resumenes", None)
                if callable(saver2):
                    saver2()
        if "clientes" in payloads:
            saver = getattr(self, "_repo_save_clientes", None)
            if callable(saver):
                saver(payloads["clientes"])
    except Exception:
        raise


def _os_refresh_stock_views(self) -> None:
    try:
        if callable(_svc_refresh_ui_domains):
            _svc_refresh_ui_domains(self, "productos")
    except Exception:
        pass
    for name in ("_productos_refrescar", "_stock_movimientos_refrescar"):
        try:
            fn = getattr(self, name, None)
            if callable(fn):
                fn()
        except Exception:
            pass

def _os_repuesto_limpiar_estado_autodesc(self) -> None:
    try:
        self._os_rep_last_autodesc_codigo = ""
        self._os_rep_last_autodesc_desc = ""
    except Exception:
        pass


def _os_repuesto_set_estado_autodesc(self, codigo: str, desc: str) -> None:
    try:
        self._os_rep_last_autodesc_codigo = _os_norm_codigo(codigo)
        self._os_rep_last_autodesc_desc = str(desc or "").strip()
    except Exception:
        pass


def _os_repuesto_desc_actual_es_autodesc(self) -> bool:
    try:
        actual = str(self.os_rep_vars["descripcion"].get() or "").strip()
        last_desc = str(getattr(self, "_os_rep_last_autodesc_desc", "") or "").strip()
        return bool(last_desc) and actual == last_desc
    except Exception:
        return False


def _os_repuesto_autocompletar_descripcion(self, *_args) -> None:
    """Autocompleta descripción desde Productos y limpia la descripción vieja si cambia el código.

    Regla segura:
    - Si el código existe en Productos: pisa la descripción con la del producto.
    - Si el código se borra o deja de existir: borra la descripción solo si esa descripción
      había sido autocompletada por el código anterior.
    - Si el usuario escribió una descripción manual diferente, no la toca.
    """
    try:
        codigo = str(self.os_rep_vars["codigo"].get() or "").strip()
    except Exception:
        codigo = ""

    if not codigo:
        if _os_repuesto_desc_actual_es_autodesc(self):
            try:
                self.os_rep_vars["descripcion"].set("")
            except Exception:
                pass
        _os_repuesto_limpiar_estado_autodesc(self)
        return

    prod = _os_buscar_producto_por_codigo(self, codigo)
    if not prod:
        if _os_repuesto_desc_actual_es_autodesc(self):
            try:
                self.os_rep_vars["descripcion"].set("")
            except Exception:
                pass
        _os_repuesto_limpiar_estado_autodesc(self)
        return

    desc = str(prod.get("descripcion", "") or "").strip()
    if not desc:
        if _os_repuesto_desc_actual_es_autodesc(self):
            try:
                self.os_rep_vars["descripcion"].set("")
            except Exception:
                pass
        _os_repuesto_limpiar_estado_autodesc(self)
        return

    try:
        self.os_rep_vars["descripcion"].set(desc)
        _os_repuesto_set_estado_autodesc(self, codigo, desc)
    except Exception:
        pass


def _os_repuesto_programar_autodescripcion(self, *_args) -> None:
    try:
        old_job = getattr(self, "_os_rep_autodesc_job", None)
        if old_job:
            self.after_cancel(old_job)
    except Exception:
        pass
    try:
        self._os_rep_autodesc_job = self.after(120, lambda: _os_repuesto_autocompletar_descripcion(self))
    except Exception:
        _os_repuesto_autocompletar_descripcion(self)


def _os_repuesto_current(self) -> dict[str, Any]:
    cantidad = _safe_float(self.os_rep_vars["cantidad"].get())
    precio = _safe_float(self.os_rep_vars["precio"].get())
    return {
        "codigo": str(self.os_rep_vars["codigo"].get() or "").strip(),
        "descripcion": str(self.os_rep_vars["descripcion"].get() or "").strip(),
        "cantidad": cantidad,
        "precio": precio,
        "total": round(cantidad * precio, 2),
    }


def _os_repuestos_refresh(self) -> None:
    tv = getattr(self, "os_repuestos_tree", None)
    if tv is None:
        return
    try:
        for iid in tv.get_children():
            tv.delete(iid)
        for idx, item in enumerate(list(getattr(self, "os_repuestos", []) or [])):
            tv.insert("", "end", iid=str(idx), values=(
                item.get("codigo", ""),
                item.get("descripcion", ""),
                _fmt_money(item.get("cantidad", 0)),
                _fmt_money(item.get("precio", 0)),
                _fmt_money(item.get("total", 0)),
            ))
    except Exception:
        pass
    _os_recalcular_totales(self)


def _os_repuesto_add(self) -> None:
    try:
        _os_repuesto_autocompletar_descripcion(self)
        item = _os_repuesto_current(self)
        if not item.get("codigo") and not item.get("descripcion"):
            messagebox.showwarning("Órdenes de servicio", "Ingresá al menos código o descripción del repuesto.", parent=getattr(self, "os_tab_frame", None))
            return
        self.os_repuestos.append(item)
        for var in self.os_rep_vars.values():
            var.set("")
        _os_repuesto_limpiar_estado_autodesc(self)
        self.os_rep_vars["cantidad"].set("1")
        self.os_rep_vars["precio"].set("0")
        _os_repuestos_refresh(self)
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo agregar el repuesto.\n\n{exc}")


def _os_repuesto_selected_index(self) -> int | None:
    try:
        sel = self.os_repuestos_tree.selection()
        if not sel:
            return None
        return int(sel[0])
    except Exception:
        return None


def _os_repuesto_load_selected(self) -> None:
    idx = _os_repuesto_selected_index(self)
    if idx is None:
        return
    try:
        item = self.os_repuestos[idx]
        for key in ("codigo", "descripcion"):
            self.os_rep_vars[key].set(str(item.get(key) or ""))
        self.os_rep_vars["cantidad"].set(_fmt_money(item.get("cantidad", 0)))
        self.os_rep_vars["precio"].set(_fmt_money(item.get("precio", 0)))
        # Si la descripción cargada coincide con el producto, recordar que era automática.
        # Así, si luego se borra o modifica el código, también se limpia esa descripción.
        try:
            codigo = str(item.get("codigo") or "").strip()
            desc = str(item.get("descripcion") or "").strip()
            prod = _os_buscar_producto_por_codigo(self, codigo) if codigo else None
            prod_desc = str((prod or {}).get("descripcion", "") or "").strip()
            if codigo and desc and prod_desc and desc == prod_desc:
                _os_repuesto_set_estado_autodesc(self, codigo, desc)
            else:
                _os_repuesto_limpiar_estado_autodesc(self)
        except Exception:
            _os_repuesto_limpiar_estado_autodesc(self)
    except Exception:
        pass


def _os_repuesto_update_selected(self) -> None:
    idx = _os_repuesto_selected_index(self)
    if idx is None:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná un repuesto para modificar.")
        return
    try:
        _os_repuesto_autocompletar_descripcion(self)
        self.os_repuestos[idx] = _os_repuesto_current(self)
        _os_repuesto_limpiar_estado_autodesc(self)
        _os_repuestos_refresh(self)
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo modificar el repuesto.\n\n{exc}")


def _os_repuesto_delete_selected(self) -> None:
    idx = _os_repuesto_selected_index(self)
    if idx is None:
        return
    try:
        del self.os_repuestos[idx]
        _os_repuestos_refresh(self)
    except Exception:
        pass


def _os_recalcular_totales(self, *_args) -> dict[str, float]:
    try:
        rep_total = sum(_safe_float(x.get("total", 0)) for x in list(getattr(self, "os_repuestos", []) or []))
        mano = _safe_float(self.os_vars["mano_obra_precio"].get())
        importe = round(rep_total + mano, 2)
        iva_pct = _safe_float(self.os_vars["iva_pct"].get())
        iva_monto = round(importe * iva_pct / 100.0, 2)
        total = round(importe + iva_monto, 2)
        self.os_total_repuestos_var.set(_fmt_money(rep_total))
        self.os_importe_var.set(_fmt_money(importe))
        self.os_iva_monto_var.set(_fmt_money(iva_monto))
        self.os_total_var.set(_fmt_money(total))
        return {"repuestos": rep_total, "mano_obra": mano, "importe": importe, "iva_pct": iva_pct, "iva_monto": iva_monto, "total": total}
    except Exception:
        return {"repuestos": 0.0, "mano_obra": 0.0, "importe": 0.0, "iva_pct": 0.0, "iva_monto": 0.0, "total": 0.0}


# ---------------------------------------------------------------------------
# Registro / PDF
# ---------------------------------------------------------------------------

def _os_next_num(data: dict[str, Any]) -> int:
    meta = data.setdefault("_meta", {})
    try:
        n = int(meta.get("next_num") or 1)
    except Exception:
        n = 1
    meta["next_num"] = n + 1
    return n


def _os_numero_manual(self) -> str:
    try:
        var = getattr(self, "os_vars", {}).get("numero")
        if var is not None:
            return str(var.get() or "").strip()
    except Exception:
        pass
    return ""


def _os_normalizar_numero(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def _os_validar_numero_unico(data: dict[str, Any], numero: str, uid_actual: str = "") -> None:
    num_norm = _os_normalizar_numero(numero)
    if not num_norm:
        raise ValueError("El número de orden de servicio no puede quedar vacío.")
    for row in list((data or {}).get("items") or []):
        if not isinstance(row, dict):
            continue
        if str(row.get("uid") or "") == str(uid_actual or ""):
            continue
        if _os_normalizar_numero(row.get("numero")) == num_norm:
            raise ValueError(f"Ya existe una orden de servicio con el número {numero}.")


def _os_actualizar_next_num_por_manual(data: dict[str, Any], numero: str) -> None:
    """Si el usuario carga una OS vieja con número papel alto, evitar que el
    próximo número automático vuelva para atrás.
    """
    try:
        m = re.search(r"(\d+)(?!.*\d)", str(numero or ""))
        if not m:
            return
        n = int(m.group(1))
        meta = data.setdefault("_meta", {})
        actual = int(meta.get("next_num") or 1)
        if n >= actual:
            meta["next_num"] = n + 1
    except Exception:
        pass


def _os_collect_record(self) -> dict[str, Any]:
    totals = _os_recalcular_totales(self)
    data = _os_ensure_data(self)
    uid = str(getattr(self, "os_record_uid", "") or "").strip()
    existing = None
    for row in list(data.get("items") or []):
        if str(row.get("uid") or "") == uid:
            existing = row
            break
    numero_manual = _os_numero_manual(self)
    if existing:
        uid = str(existing.get("uid") or uid)
        numero = numero_manual or str(existing.get("numero") or "").strip()
        _os_validar_numero_unico(data, numero, uid)
        _os_actualizar_next_num_por_manual(data, numero)
    else:
        uid = uid or str(uuid.uuid4())
        if numero_manual:
            numero = numero_manual
            _os_validar_numero_unico(data, numero, uid)
            _os_actualizar_next_num_por_manual(data, numero)
        else:
            n = _os_next_num(data)
            numero = f"OS-{n:06d}"
            _os_validar_numero_unico(data, numero, uid)

    record = {
        "uid": uid,
        "numero": numero,
        "fecha": str(self.os_vars["fecha"].get() or "").strip() or _today_str(),
        "estado": _os_estado_normalizar(self.os_vars.get("estado").get() if self.os_vars.get("estado") is not None else OS_ESTADO_DEFAULT),
        "estado_historial": _deepcopy(list((existing or {}).get("estado_historial") or [])),
        # V119UN2: garantía/reclamo retirado de Órdenes de servicio.
        # Se guardan valores neutros solo por compatibilidad con registros viejos.
        "garantia_estado": OS_GARANTIA_DEFAULT,
        "garantia_referencia": "",
        "garantia_observaciones": "",
        "garantia_historial": [],
        "no_afectar_cuenta_corriente": bool(getattr(self, "os_no_afectar_ctacte_var", None).get()) if getattr(self, "os_no_afectar_ctacte_var", None) is not None else False,
        "cliente": str(self.os_vars["cliente"].get() or "").strip(),
        "domicilio": str(self.os_vars["domicilio"].get() or "").strip(),
        "codigo_postal": str(self.os_vars["codigo_postal"].get() or "").strip(),
        "localidad": str(self.os_vars["localidad"].get() or "").strip(),
        "telefono": str(self.os_vars["telefono"].get() or "").strip(),
        "provincia": str(self.os_vars["provincia"].get() or "").strip(),
        "ubicacion_tambo": str(self.os_vars["ubicacion_tambo"].get() or "").strip(),
        "usina_remitente": str(self.os_vars["usina_remitente"].get() or "").strip(),
        "tambo_numero": str(self.os_vars["tambo_numero"].get() or "").strip(),
        "equipo_marca": str(self.os_vars["equipo_marca"].get() or "").strip(),
        "unidades_ordeno": str(self.os_vars["unidades_ordeno"].get() or "").strip(),
        "tipo_bomba": str(self.os_vars["tipo_bomba"].get() or "").strip(),
        "tipo_pulsado": str(self.os_vars["tipo_pulsado"].get() or "").strip(),
        "caracteristicas_unidades": str(self.os_vars["caracteristicas_unidades"].get() or "").strip(),
        "dia_hora": str(self.os_vars["dia_hora"].get() or "").strip(),
        "repuestos": _deepcopy(list(getattr(self, "os_repuestos", []) or [])),
        "adjuntos": _os_adjuntos_normalize(getattr(self, "os_adjuntos", []) or []),
        "adjuntos_carpeta": str((existing or {}).get("adjuntos_carpeta") or "") if existing else "",
        "adjuntos_warnings": _deepcopy(list((existing or {}).get("adjuntos_warnings") or [])) if existing else [],
        "detalle_mano_obra": self.os_detalle_mano_obra_text.get("1.0", "end").strip(),
        "mano_obra_precio": totals["mano_obra"],
        "observaciones": self.os_observaciones_text.get("1.0", "end").strip(),
        "importe": totals["importe"],
        "iva_pct": totals["iva_pct"],
        "iva_monto": totals["iva_monto"],
        "total": totals["total"],
        "pdf_path": str(existing.get("pdf_path") or "") if existing else "",
        "comprobantes_generados": _deepcopy(list((existing or {}).get("comprobantes_generados") or [])),
        "creado_at": str(existing.get("creado_at") or _now_iso()) if existing else _now_iso(),
        "actualizado_at": _now_iso(),
    }
    # V27: si la orden viene desde la app, al cargarla en Nueva orden y guardarla
    # debe conservar la trazabilidad móvil y el PDF firmado original sin precios.
    if isinstance(existing, dict) and bool(existing.get("origen_mobile")):
        for k, v in list(existing.items()):
            if (
                str(k).startswith("mobile_")
                or str(k).startswith("origen_mobile")
                or k in {"firma_base64", "aclaracion_firma", "adjuntos_carpeta", "adjuntos_warnings"}
            ):
                try:
                    record[k] = _deepcopy(v)
                except Exception:
                    record[k] = v
        constancia_path = str(
            existing.get("mobile_pdf_constancia_path")
            or existing.get("mobile_constancia_pdf_path")
            or existing.get("pdf_path")
            or ""
        )
        if constancia_path:
            record["mobile_pdf_constancia_path"] = constancia_path
            record["mobile_constancia_pdf_path"] = constancia_path
            record.setdefault("mobile_pdf_constancia_filename", os.path.basename(constancia_path))
            record.setdefault("mobile_pdf_constancia_tipo_carpeta", MOBILE_OS_CONSTANCIA_FOLDER)
        record["origen_mobile"] = True
        record["mobile_cargada_en_orden_pc"] = True
        record["mobile_cargada_en_orden_pc_at"] = _now_iso()
        # Al guardar desde el formulario normal, queda valorizada según los precios cargados.
        record["mobile_valorizada"] = True
        record["mobile_valorizacion_estado"] = "valorizada"
        record["mobile_valorizada_at"] = _now_iso()
        record["mobile_valorizada_por"] = "pc_ordenes_servicio"
    return record


def _os_pdf_path(record: dict[str, Any], source: Any = None) -> str:
    year, month, ymd = _parse_date_for_path(str(record.get("fecha") or ""))
    cliente = _sanitize_name(str(record.get("cliente") or "SIN CLIENTE").split("|", 1)[0].strip() or "SIN CLIENTE")

    # Primero intenta usar la carpeta compartida configurada en el programa,
    # igual que Facturas / Recibos / Resúmenes / Remitos.
    # Si no hay carpeta compartida habilitada o falla el acceso, vuelve a la
    # carpeta local histórica de Órdenes de servicio.
    root = ""
    try:
        from gv_core_shared_files import build_shared_document_folder
        shared_folder = build_shared_document_folder(
            source,
            kind="pdf",
            tipo=OS_FOLDER_NAME,
            entidad=cliente,
            fecha=str(record.get("fecha") or ""),
            usar_entidad=True,
            usar_fecha=True,
        )
        if shared_folder:
            root = shared_folder
    except Exception:
        root = ""

    if not root:
        root = os.path.join(_carpeta_os(), cliente, year, month)

    os.makedirs(root, exist_ok=True)
    filename = f"OrdenServicio_{_sanitize_name(record.get('numero'))}_{cliente}_{ymd}.pdf"
    return os.path.join(root, filename)


def _os_make_pdf(self, record: dict[str, Any], path: str) -> str:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image

    def esc(s: Any) -> str:
        return str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    styles = getSampleStyleSheet()
    normal = ParagraphStyle("OSNormal", parent=styles["Normal"], fontName="Helvetica", fontSize=9, leading=11)
    small = ParagraphStyle("OSSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10)
    bold = ParagraphStyle("OSBold", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=11)
    title = ParagraphStyle("OSTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=15, leading=18, alignment=1)

    doc = SimpleDocTemplate(path, pagesize=A4, rightMargin=14 * mm, leftMargin=14 * mm, topMargin=12 * mm, bottomMargin=14 * mm)
    story: list[Any] = []

    logo_cell: Any = ""
    try:
        logo_path = _cfg_value("ruta_recurso", lambda x: os.path.join(_base_dir(), x))(_cfg_value("LOGO_ARCHIVO", "logo_varitambo.png"))
        if logo_path and os.path.exists(logo_path):
            logo_cell = Image(logo_path, width=48 * mm, height=15 * mm, kind="proportional")
    except Exception:
        logo_cell = ""

    empresa_nombre = _cfg_value("EMPRESA_NOMBRE", "VARITAMBO")
    empresa_lineas = list(_cfg_value("EMPRESA_LINEAS", []))
    if not empresa_lineas:
        empresa_lineas = [
            "Titular: José M. Meinardi",
            "CUIT: 20-40572762-6",
            "Dirección: Mitre 143, Las Varillas; Córdoba",
            "Tel: 351-8107237 / 353-5668395",
            "Email: varitambojosemeinardi@gmail.com",
        ]
    empresa_txt = f"<b>{esc(empresa_nombre)}</b><br/>" + "<br/>".join(esc(x) for x in empresa_lineas)
    # El técnico se presenta inmediatamente debajo del estado en el encabezado,
    # manteniendo el mismo dato y las mismas reglas de compatibilidad del PDF previo.
    datos_tecnicos = record.get("datos_tecnicos") if isinstance(record.get("datos_tecnicos"), dict) else {}
    tecnico_pdf = str(
        record.get("mobile_tecnico")
        or record.get("tecnico_nombre")
        or datos_tecnicos.get("tecnico_nombre")
        or ""
    ).strip()
    encabezado_derecho = (
        f"<b>ORDEN DE SERVICIO</b><br/><br/>N° {esc(record.get('numero'))}"
        f"<br/>Fecha: {esc(record.get('fecha'))}"
        f"<br/>Estado: {esc(_os_estado_normalizar(record.get('estado')))}"
    )
    if tecnico_pdf:
        encabezado_derecho += f"<br/>Técnico: {esc(tecnico_pdf)}"
    header = Table([[logo_cell, Paragraph(empresa_txt, normal), Paragraph(encabezado_derecho, normal)]], colWidths=[52 * mm, 82 * mm, 48 * mm])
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

    def _kv(label: str, key: str) -> list[Any]:
        return [Paragraph(f"<b>{esc(label)}</b>", small), Paragraph(esc(record.get(key, "")), small)]

    def _kv_row(label1: str, key1: str, label2: str = "", key2: str = "") -> list[Any]:
        left = _kv(label1, key1)
        right = _kv(label2, key2) if label2 else ["", ""]
        return left + right

    datos = [
        _kv_row("Cliente", "cliente", "Domicilio", "domicilio"),
        _kv_row("Código postal", "codigo_postal", "Localidad", "localidad"),
        _kv_row("Teléfono", "telefono", "Provincia", "provincia"),
        _kv_row("Ubicación del tambo", "ubicacion_tambo", "Usina remitente", "usina_remitente"),
        _kv_row("Tambo N°", "tambo_numero", "Día y hora", "dia_hora"),
    ]
    t_datos = Table(datos, colWidths=[36 * mm, 55 * mm, 32 * mm, 59 * mm])
    estilos_datos = [
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke),
        ("BACKGROUND", (2, 0), (2, -1), colors.whitesmoke),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    t_datos.setStyle(TableStyle(estilos_datos))
    story.append(Paragraph("<b>Datos del cliente / tambo</b>", bold))
    story.append(t_datos)
    story.append(Spacer(1, 8))

    equipo = [
        _kv_row("Características del equipo y marca", "equipo_marca", "Unidades de ordeño", "unidades_ordeno"),
        _kv_row("Tipo de bomba", "tipo_bomba", "Tipo de pulsado", "tipo_pulsado"),
        [Paragraph("<b>Características de unidades de ordeño</b>", small), Paragraph(esc(record.get("caracteristicas_unidades", "")), small), "", ""],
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


    rep_rows = [[Paragraph("<b>Código</b>", small), Paragraph("<b>Descripción</b>", small), Paragraph("<b>Cant.</b>", small), Paragraph("<b>Precio</b>", small), Paragraph("<b>Total</b>", small)]]
    for r in list(record.get("repuestos") or []):
        rep_rows.append([
            Paragraph(esc(r.get("codigo", "")), small),
            Paragraph(esc(r.get("descripcion", "")), small),
            Paragraph(_fmt_money(r.get("cantidad", 0)), small),
            Paragraph("$ " + _fmt_money(r.get("precio", 0)), small),
            Paragraph("$ " + _fmt_money(r.get("total", 0)), small),
        ])
    if len(rep_rows) == 1:
        rep_rows.append(["", Paragraph("Sin repuestos cargados", small), "", "", ""])
    t_rep = Table(rep_rows, colWidths=[25 * mm, 78 * mm, 18 * mm, 30 * mm, 31 * mm], repeatRows=1)
    t_rep.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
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

    story.append(_text_box("Detalle de mano de obra", str(record.get("detalle_mano_obra") or "")))
    story.append(Spacer(1, 6))
    story.append(_text_box("Observaciones", str(record.get("observaciones") or "")))
    story.append(Spacer(1, 8))

    adjuntos_pdf = _os_adjuntos_normalize(record.get("adjuntos"))
    if adjuntos_pdf:
        adj_rows = [[Paragraph("<b>Archivo</b>", small), Paragraph("<b>Tamaño</b>", small)]]
        for adj in adjuntos_pdf[:18]:
            adj_rows.append([
                Paragraph(esc(adj.get("nombre", "")), small),
                Paragraph(esc(_os_format_file_size(adj.get("size_bytes", 0)) or "-"), small),
            ])
        if len(adjuntos_pdf) > 18:
            adj_rows.append([Paragraph(esc(f"... y {len(adjuntos_pdf) - 18} adjunto(s) más"), small), ""])
        t_adj = Table(adj_rows, colWidths=[142 * mm, 40 * mm], repeatRows=1)
        t_adj.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
            ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(Paragraph("<b>Fotos / archivos adjuntos registrados</b>", bold))
        story.append(t_adj)
        story.append(Spacer(1, 8))

    repuestos_total_pdf = sum(_safe_float((r or {}).get("total", 0), 0) for r in list(record.get("repuestos") or []) if isinstance(r, dict))
    mano_obra_pdf = _safe_float(record.get("mano_obra_precio", 0), 0)
    tot = Table([
        ["Repuestos", "$ " + _fmt_money(repuestos_total_pdf)],
        ["Servicio, mano de obra y viaje", "$ " + _fmt_money(mano_obra_pdf)],
        ["Importe neto", "$ " + _fmt_money(record.get("importe", 0))],
        [f"IVA {_fmt_pct(record.get('iva_pct', 0))}%", "$ " + _fmt_money(record.get("iva_monto", 0))],
        ["TOTAL", "$ " + _fmt_money(record.get("total", 0))],
    ], colWidths=[52 * mm, 38 * mm])
    tot.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.8, colors.black),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0, 4), (-1, 4), colors.whitesmoke),
        ("FONTNAME", (0, 4), (-1, 4), "Helvetica-Bold"),
        ("ALIGN", (1, 0), (1, -1), "RIGHT"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(Table([["", tot]], colWidths=[99 * mm, 83 * mm]))
    story.append(Spacer(1, 12))
    story.append(Paragraph("Firma y aclaración: __________________________________________", normal))

    doc.build(story)
    return path


def _os_register_generated_pdf(self, record: dict[str, Any], path: str) -> None:
    try:
        from gv_core_shared_files import register_generated_file
        register_generated_file(
            self,
            file_path=path,
            kind="pdf",
            tipo_documento="ORDEN DE SERVICIO",
            tipo_carpeta=OS_FOLDER_NAME,
            coleccion_origen=OS_COLLECTION,
            entidad=str(record.get("cliente") or ""),
            entidad_tipo="cliente",
            fecha_documento=str(record.get("fecha") or ""),
            numero_documento=str(record.get("numero") or ""),
            metadata_extra={"uid": record.get("uid", ""), "total": record.get("total", 0), "items": len(record.get("repuestos") or []), "adjuntos": _os_adjuntos_count(record)},
        )
    except Exception:
        pass


def _os_save_and_pdf(self, open_pdf: bool = False) -> None:
    """Guarda la orden sin bloquear el bucle de eventos de Tk.

    La lectura del formulario y las confirmaciones se hacen en el hilo de UI.
    Persistencia, stock, copia de adjuntos, PDF y registro del comprobante se
    ejecutan en un trabajador; toda interacción con Tk vuelve al hilo principal.
    """
    if bool(getattr(self, "_os_guardado_en_curso", False)):
        return

    # La pregunta y la lectura de widgets deben ocurrir en el hilo principal.
    try:
        resp = messagebox.askyesno(
            "Cuenta corriente",
            "¿Desea impactar esta Orden de Servicio en Cuenta Corriente / Resumen?",
            parent=getattr(self, "os_tab_frame", None),
        )
        self.os_no_afectar_ctacte_var.set(not bool(resp))
    except Exception:
        pass

    try:
        _os_guardar_cliente_desde_form(self)
        record = _os_collect_record(self)
        try:
            self.os_vars["numero"].set(str(record.get("numero") or ""))
        except Exception:
            pass
        if not record.get("cliente"):
            messagebox.showwarning(
                "Órdenes de servicio", "Seleccioná o escribí un cliente.",
                parent=getattr(self, "os_tab_frame", None),
            )
            return

        stock_insuficiente = _os_stock_precheck_insuficiente(self, record)
        if stock_insuficiente:
            if not _os_stock_insuficiente_confirmar(self, stock_insuficiente):
                return
            record["_stock_insuficiente_confirmado"] = stock_insuficiente
    except Exception as exc:
        messagebox.showerror(
            "Órdenes de servicio",
            f"No se pudo preparar la orden para guardar.\n\n{type(exc).__name__}: {exc}",
            parent=getattr(self, "os_tab_frame", None),
        )
        return

    # Copias para recuperación si falla cualquier operación del trabajador.
    snapshots = {}
    for attr in ("ordenes_servicio", "stock_movimientos", "productos", "resumenes", "clientes"):
        try:
            snapshots[attr] = _deepcopy(getattr(self, attr, None))
        except Exception:
            snapshots[attr] = None

    # Ventana liviana: se crea ANTES de arrancar el trabajo pesado.
    progress = None
    try:
        parent = getattr(self, "os_tab_frame", None)
        progress = tk.Toplevel(parent.winfo_toplevel() if parent is not None else self)
        progress.title("Guardando orden de servicio")
        progress.resizable(False, False)
        try:
            progress.transient(parent.winfo_toplevel() if parent is not None else self)
        except Exception:
            pass
        body = ttk.Frame(progress, padding=18)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"Guardando {record.get('numero', 'orden de servicio')}…").pack(anchor="w", pady=(0, 10))
        bar = ttk.Progressbar(body, mode="indeterminate", length=340)
        bar.pack(fill="x")
        ttk.Label(body, text="Guardando datos, actualizando stock y generando PDF.\nNo cierres el programa durante este proceso.").pack(anchor="w", pady=(10, 0))
        bar.start(10)
        progress.protocol("WM_DELETE_WINDOW", lambda: None)
        progress.update_idletasks()
        try:
            progress.grab_set()
        except Exception:
            pass
        # Centrar sobre la ventana principal sin depender de una geometría fija.
        try:
            progress.update_idletasks()
            x = parent.winfo_toplevel().winfo_rootx() + max(0, (parent.winfo_toplevel().winfo_width() - progress.winfo_width()) // 2)
            y = parent.winfo_toplevel().winfo_rooty() + max(0, (parent.winfo_toplevel().winfo_height() - progress.winfo_height()) // 2)
            progress.geometry(f"+{x}+{y}")
        except Exception:
            pass
    except Exception:
        # La barra es deseable pero nunca debe impedir el guardado por sí misma.
        progress = None

    self._os_guardado_en_curso = True
    result_queue = queue.Queue()

    def _worker():
        try:
            stock_result = _os_stock_sync_record(self, record)
            path = _os_pdf_path(record, self)
            adjuntos_result = _os_adjuntos_sync_record(self, record, path)
            _os_make_pdf(self, record, path)
            record["pdf_path"] = path

            ctacte_result = _os_ctacte_sync_record(self, record)
            data = _os_ensure_data(self)
            items = list(data.get("items") or [])
            replaced = False
            for i, old_row in enumerate(items):
                if str(old_row.get("uid") or "") == str(record.get("uid") or ""):
                    items[i] = record
                    replaced = True
                    break
            if not replaced:
                items.append(record)
            data["items"] = items
            setattr(self, "ordenes_servicio", data)

            _os_persist_data_stock(
                self, data, include_resumenes=True, include_clientes=True
            )
            _os_register_generated_pdf(self, record, path)
            result_queue.put(("ok", {
                "record": record,
                "path": path,
                "stock_result": stock_result or {},
                "adjuntos_result": adjuntos_result or {},
                "ctacte_result": ctacte_result or {},
                "open_pdf": bool(open_pdf),
            }))
        except Exception as exc:
            result_queue.put(("error", (type(exc).__name__, str(exc))))

    def _close_progress():
        try:
            if progress is not None and progress.winfo_exists():
                try:
                    progress.grab_release()
                except Exception:
                    pass
                progress.destroy()
        except Exception:
            pass

    def _finish_success(payload):
        self._os_guardado_en_curso = False
        record_done = payload["record"]
        path = payload["path"]
        stock_result = payload["stock_result"]
        adjuntos_result = payload["adjuntos_result"]
        ctacte_result = payload["ctacte_result"]
        try:
            self.os_record_uid = str(record_done.get("uid") or "")
            _os_update_edit_mode(self)
        except Exception:
            pass

        warnings = list((stock_result or {}).get("warnings") or [])
        applied = list((stock_result or {}).get("applied") or [])
        extra = f"\n\nStock descontado: {len(applied)} movimiento(s)."
        if warnings:
            extra += "\n\nAvisos de stock:\n- " + "\n- ".join(warnings[:8])
            if len(warnings) > 8:
                extra += f"\n- ... y {len(warnings) - 8} aviso(s) más."
        adj_copiados = list((adjuntos_result or {}).get("copied") or [])
        adj_warnings = list((adjuntos_result or {}).get("warnings") or [])
        if adj_copiados:
            extra += f"\n\nAdjuntos copiados: {len(adj_copiados)} archivo(s)."
        if adj_warnings:
            extra += "\n\nAvisos de adjuntos:\n- " + "\n- ".join(adj_warnings[:6])
            if len(adj_warnings) > 6:
                extra += f"\n- ... y {len(adj_warnings) - 6} aviso(s) más."
        ctacte_warnings = list((ctacte_result or {}).get("warnings") or [])
        if (ctacte_result or {}).get("applied"):
            extra += f"\n\nResumen de cuenta: cargo registrado/actualizado (ítem {(ctacte_result or {}).get('item_id', '')})."
        elif (ctacte_result or {}).get("skipped_manual"):
            extra += "\n\nResumen de cuenta: no impactado por opción manual de la orden."
            if int((ctacte_result or {}).get("removed", 0) or 0) > 0:
                extra += f"\nCargo automático anterior eliminado: {int((ctacte_result or {}).get('removed', 0) or 0)}."
            if ctacte_warnings:
                extra += "\nAvisos de resumen de cuenta:\n- " + "\n- ".join(ctacte_warnings[:6])
        elif ctacte_warnings:
            extra += "\n\nAvisos de resumen de cuenta:\n- " + "\n- ".join(ctacte_warnings[:6])

        messagebox.showinfo(
            "Órdenes de servicio",
            f"Orden guardada correctamente.\n\n{record_done.get('numero')}\n{path}{extra}",
            parent=getattr(self, "os_tab_frame", None),
        )
        if payload.get("open_pdf"):
            _open_path(path)

        # Refrescos de interfaz escalonados tras finalizar la persistencia.
        def _refresh_history():
            try:
                _os_hist_refresh(self)
            except Exception:
                pass
        def _refresh_mobile():
            try:
                if callable(getattr(self, "_mobile_panel_refresh", None)):
                    self._mobile_panel_refresh(silent=True)
            except Exception:
                pass
        def _refresh_stock():
            try:
                _os_refresh_stock_views(self)
            except Exception:
                pass
        def _refresh_ctacte():
            try:
                _os_refresh_resumen_views(self, str((ctacte_result or {}).get("cliente_key", "") or ""))
            except Exception:
                pass
        try:
            self.after(80, _refresh_history)
            self.after(180, _refresh_mobile)
            self.after(300, _refresh_stock)
            self.after(420, _refresh_ctacte)
        except Exception:
            _refresh_history()
            _refresh_mobile()
            _refresh_stock()
            _refresh_ctacte()

    def _poll_result():
        try:
            state, payload = result_queue.get_nowait()
        except queue.Empty:
            try:
                self.after(100, _poll_result)
            except Exception:
                self._os_guardado_en_curso = False
                _close_progress()
            return

        _close_progress()
        if state == "ok":
            _finish_success(payload)
            return

        self._os_guardado_en_curso = False
        # Restaurar las estructuras en el hilo principal si falló el guardado.
        for attr, value in snapshots.items():
            if value is not None:
                try:
                    setattr(self, attr, value)
                except Exception:
                    pass
        try:
            messagebox.showerror(
                "Órdenes de servicio",
                f"No se pudo guardar/generar el PDF.\n\n{payload[0]}: {payload[1]}",
                parent=getattr(self, "os_tab_frame", None),
            )
        except Exception:
            pass

    threading.Thread(target=_worker, name="VARITAMBO-GuardarOrdenServicio", daemon=True).start()
    self.after(100, _poll_result)


def _os_save_and_pdf_legacy(self, open_pdf: bool = False) -> None:
    data_snapshot = _deepcopy(getattr(self, "ordenes_servicio", None))
    stock_snapshot = _deepcopy(getattr(self, "stock_movimientos", None))
    productos_snapshot = _deepcopy(getattr(self, "productos", None))
    resumenes_snapshot = _deepcopy(getattr(self, "resumenes", None))
    clientes_snapshot = _deepcopy(getattr(self, "clientes", None))
    try:
        try:
            resp = messagebox.askyesno(
                "Cuenta corriente",
                "¿Desea impactar esta Orden de Servicio en Cuenta Corriente / Resumen?",
                parent=getattr(self, "os_tab_frame", None)
            )
            self.os_no_afectar_ctacte_var.set(not bool(resp))
        except Exception:
            pass

        _os_guardar_cliente_desde_form(self)
        record = _os_collect_record(self)
        try:
            self.os_vars["numero"].set(str(record.get("numero") or ""))
        except Exception:
            pass
        if not record.get("cliente"):
            messagebox.showwarning("Órdenes de servicio", "Seleccioná o escribí un cliente.", parent=getattr(self, "os_tab_frame", None))
            return

        # Antes de tocar stock/persistencia, se valida si algún código existente en
        # Productos quedaría negativo. En edición se simula primero la reversión de
        # los movimientos anteriores de esta misma orden y después los repuestos nuevos.
        stock_insuficiente = _os_stock_precheck_insuficiente(self, record)
        if stock_insuficiente:
            if not _os_stock_insuficiente_confirmar(self, stock_insuficiente):
                return
            record["_stock_insuficiente_confirmado"] = stock_insuficiente

        # Primero se sincroniza stock en memoria. Si se está modificando una orden,
        # se revierte lo anterior y se aplica lo nuevo, sin duplicar salidas.
        stock_result = _os_stock_sync_record(self, record)

        path = _os_pdf_path(record, self)
        adjuntos_result = _os_adjuntos_sync_record(self, record, path)
        _os_make_pdf(self, record, path)
        record["pdf_path"] = path

        # Impacto automático en Resúmenes de cuenta: la orden queda como cargo
        # pendiente del cliente. No genera el PDF del resumen, solo agrega/actualiza
        # el ítem para que aparezca en la cuenta corriente.
        ctacte_result = _os_ctacte_sync_record(self, record)

        data = _os_ensure_data(self)
        items = list(data.get("items") or [])
        replaced = False
        for i, old in enumerate(items):
            if str(old.get("uid") or "") == str(record.get("uid") or ""):
                items[i] = record
                replaced = True
                break
        if not replaced:
            items.append(record)
        data["items"] = items
        setattr(self, "ordenes_servicio", data)
        try:
            _os_guardar_cliente_desde_form(self)
        except Exception:
            pass

        _os_persist_data_stock(
            self,
            data,
            include_resumenes=True,
            include_clientes=True,
        )
        _os_register_generated_pdf(self, record, path)
        self.os_record_uid = str(record.get("uid") or "")
        _os_update_edit_mode(self)
        _os_hist_refresh(self)
        try:
            if callable(getattr(self, "_mobile_panel_refresh", None)):
                self._mobile_panel_refresh(silent=True)
        except Exception:
            pass
        _os_refresh_stock_views(self)
        _os_refresh_resumen_views(self, str((ctacte_result or {}).get("cliente_key", "") or ""))

        warnings = list((stock_result or {}).get("warnings") or [])
        applied = list((stock_result or {}).get("applied") or [])
        extra = f"\n\nStock descontado: {len(applied)} movimiento(s)."
        if warnings:
            extra += "\n\nAvisos de stock:\n- " + "\n- ".join(warnings[:8])
            if len(warnings) > 8:
                extra += f"\n- ... y {len(warnings) - 8} aviso(s) más."
        adj_copiados = list((adjuntos_result or {}).get("copied") or [])
        adj_warnings = list((adjuntos_result or {}).get("warnings") or [])
        if adj_copiados:
            extra += f"\n\nAdjuntos copiados: {len(adj_copiados)} archivo(s)."
        if adj_warnings:
            extra += "\n\nAvisos de adjuntos:\n- " + "\n- ".join(adj_warnings[:6])
            if len(adj_warnings) > 6:
                extra += f"\n- ... y {len(adj_warnings) - 6} aviso(s) más."
        ctacte_warnings = list((ctacte_result or {}).get("warnings") or [])
        if (ctacte_result or {}).get("applied"):
            extra += f"\n\nResumen de cuenta: cargo registrado/actualizado (ítem {(ctacte_result or {}).get('item_id', '')})."
        elif (ctacte_result or {}).get("skipped_manual"):
            extra += "\n\nResumen de cuenta: no impactado por opción manual de la orden."
            if int((ctacte_result or {}).get("removed", 0) or 0) > 0:
                extra += f"\nCargo automático anterior eliminado: {int((ctacte_result or {}).get('removed', 0) or 0)}."
            if ctacte_warnings:
                extra += "\nAvisos de resumen de cuenta:\n- " + "\n- ".join(ctacte_warnings[:6])
                if len(ctacte_warnings) > 6:
                    extra += f"\n- ... y {len(ctacte_warnings) - 6} aviso(s) más."
        elif ctacte_warnings:
            extra += "\n\nAvisos de resumen de cuenta:\n- " + "\n- ".join(ctacte_warnings[:6])
            if len(ctacte_warnings) > 6:
                extra += f"\n- ... y {len(ctacte_warnings) - 6} aviso(s) más."
        messagebox.showinfo("Órdenes de servicio", f"Orden guardada correctamente.\n\n{record.get('numero')}\n{path}{extra}", parent=getattr(self, "os_tab_frame", None))
        if open_pdf:
            _open_path(path)
    except Exception as exc:
        try:
            if data_snapshot is not None:
                setattr(self, "ordenes_servicio", data_snapshot)
            if stock_snapshot is not None:
                setattr(self, "stock_movimientos", stock_snapshot)
            if productos_snapshot is not None:
                setattr(self, "productos", productos_snapshot)
            if resumenes_snapshot is not None:
                setattr(self, "resumenes", resumenes_snapshot)
            if clientes_snapshot is not None:
                setattr(self, "clientes", clientes_snapshot)
        except Exception:
            pass
        messagebox.showerror("Órdenes de servicio", f"No se pudo guardar/generar el PDF.\n\n{type(exc).__name__}: {exc}")



# ---------------------------------------------------------------------------
# Diagnóstico / cierre técnico de Órdenes de servicio
# ---------------------------------------------------------------------------

def _os_diag_folder() -> str:
    folder = os.path.join(_carpeta_os(), "DIAGNOSTICO")
    try:
        os.makedirs(folder, exist_ok=True)
    except Exception:
        pass
    return folder


def _os_diag_txt_path() -> str:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(_os_diag_folder(), f"Diagnostico_OrdenesServicio_{ts}.txt")


def _os_diag_add(detalles: list[dict[str, Any]], nivel: str, area: str, orden: Any, mensaje: str) -> None:
    detalles.append({
        "nivel": str(nivel or "AVISO").upper(),
        "area": str(area or "General"),
        "orden": str(orden or "-"),
        "mensaje": str(mensaje or ""),
    })


def _os_diag_orden_label(record: dict[str, Any] | None) -> str:
    record = record if isinstance(record, dict) else {}
    numero = str(record.get("numero") or "").strip()
    uid = str(record.get("uid") or "").strip()
    if numero and uid:
        return f"{numero} ({uid[:8]})"
    return numero or (uid[:8] if uid else "-")


def _os_diag_repuesto_total(rep: dict[str, Any]) -> float:
    cantidad = _safe_float((rep or {}).get("cantidad", 0))
    precio = _safe_float((rep or {}).get("precio", 0))
    total = _safe_float((rep or {}).get("total", 0))
    esperado = cantidad * precio
    if abs(total) <= 0.000001 and abs(esperado) > 0.000001:
        return round(esperado, 2)
    return round(total, 2)


def _os_diag_ctacte_linked_count(self, uid: str) -> int:
    if not uid:
        return 0
    try:
        return len(_os_ctacte_find_linked_items(self, uid) or [])
    except Exception:
        return 0


def _os_diag_calcular(self) -> dict[str, Any]:
    """Revisión no destructiva del módulo Órdenes de servicio.

    No corrige ni guarda nada: sólo detecta datos sospechosos para cerrar el
    módulo con una prueba técnica clara antes de seguir agregando funciones.
    """
    data = _os_ensure_data(self)
    items = [r for r in list(data.get("items") or []) if isinstance(r, dict)]
    detalles: list[dict[str, Any]] = []
    by_uid: dict[str, list[dict[str, Any]]] = {}
    by_numero: dict[str, list[dict[str, Any]]] = {}

    for r in items:
        uid = str(r.get("uid") or "").strip()
        numero = str(r.get("numero") or "").strip()
        if uid:
            by_uid.setdefault(uid, []).append(r)
        if numero:
            by_numero.setdefault(numero.casefold(), []).append(r)

    for r in items:
        orden = _os_diag_orden_label(r)
        uid = str(r.get("uid") or "").strip()
        numero = str(r.get("numero") or "").strip()
        cliente = str(r.get("cliente") or "").strip()

        if not uid:
            _os_diag_add(detalles, "ERROR", "Identificación", orden, "La orden no tiene UID interno. Puede traer problemas al editar, eliminar, descontar stock o vincular facturas.")
        elif len(by_uid.get(uid, [])) > 1:
            _os_diag_add(detalles, "ERROR", "Identificación", orden, f"UID duplicado: {uid}.")

        if not numero:
            _os_diag_add(detalles, "ERROR", "Identificación", orden, "La orden no tiene número visible.")
        elif len(by_numero.get(numero.casefold(), [])) > 1:
            _os_diag_add(detalles, "ERROR", "Identificación", orden, f"Número de orden duplicado: {numero}.")

        if not cliente:
            _os_diag_add(detalles, "AVISO", "Cliente", orden, "La orden no tiene cliente cargado.")

        estado_raw = str(r.get("estado") or "").strip()
        if estado_raw and estado_raw not in OS_ESTADOS:
            _os_diag_add(detalles, "AVISO", "Estado", orden, f"Estado no estándar: {estado_raw}. El sistema lo interpreta como {_os_estado_normalizar(estado_raw)}.")
        repuestos = [x for x in list(r.get("repuestos") or []) if isinstance(x, dict)]
        rep_total = round(sum(_os_diag_repuesto_total(x) for x in repuestos), 2)
        mano = round(_safe_float(r.get("mano_obra_precio", 0)), 2)
        importe = round(_safe_float(r.get("importe", 0)), 2)
        iva_pct = _safe_float(r.get("iva_pct", 0))
        iva_monto = round(_safe_float(r.get("iva_monto", 0)), 2)
        total = round(_safe_float(r.get("total", 0)), 2)
        esperado_importe = round(rep_total + mano, 2)
        esperado_iva = round(importe * iva_pct / 100.0, 2)
        esperado_total = round(importe + iva_monto, 2)
        if abs(importe - esperado_importe) > 0.05:
            _os_diag_add(detalles, "AVISO", "Totales", orden, f"Importe distinto al detalle. Detalle repuestos + mano de obra: $ {_fmt_money(esperado_importe)} | Importe guardado: $ {_fmt_money(importe)}.")
        if abs(iva_monto - esperado_iva) > 0.05:
            _os_diag_add(detalles, "AVISO", "Totales", orden, f"IVA calculado no coincide. Esperado: $ {_fmt_money(esperado_iva)} | Guardado: $ {_fmt_money(iva_monto)}.")
        if abs(total - esperado_total) > 0.05:
            _os_diag_add(detalles, "AVISO", "Totales", orden, f"Total no coincide con importe + IVA. Esperado: $ {_fmt_money(esperado_total)} | Guardado: $ {_fmt_money(total)}.")

        for idx, rep in enumerate(repuestos, start=1):
            codigo = str(rep.get("codigo") or "").strip()
            desc = str(rep.get("descripcion") or "").strip()
            cantidad = _safe_float(rep.get("cantidad", 0))
            precio = _safe_float(rep.get("precio", 0))
            if not codigo and not desc:
                _os_diag_add(detalles, "AVISO", "Repuestos", orden, f"Repuesto {idx} sin código ni descripción.")
            if cantidad < 0:
                _os_diag_add(detalles, "AVISO", "Repuestos", orden, f"Repuesto {idx} tiene cantidad negativa.")
            if precio < 0:
                _os_diag_add(detalles, "AVISO", "Repuestos", orden, f"Repuesto {idx} tiene precio negativo.")
            if codigo and cantidad > 0:
                try:
                    prod = _os_stock_find_producto(self, rep)
                except Exception:
                    prod = None
                if not isinstance(prod, dict):
                    _os_diag_add(detalles, "AVISO", "Stock", orden, f"Repuesto {idx} con código {codigo} no existe en Productos; no descuenta stock.")

        stock = r.get("stock") if isinstance(r.get("stock"), dict) else {}
        stock_movs = list(stock.get("movimientos") or []) if isinstance(stock, dict) else []
        stock_warnings = [str(x) for x in list(stock.get("warnings") or [])] if isinstance(stock, dict) else []
        if repuestos and not stock_movs and any(str(x.get("codigo") or "").strip() for x in repuestos):
            # No es error porque puede haber códigos inexistentes o servicios de stock desactivados.
            if not stock_warnings:
                _os_diag_add(detalles, "AVISO", "Stock", orden, "Tiene repuestos con código, pero no hay movimientos de stock registrados en la orden.")
        for w in stock_warnings:
            if w:
                _os_diag_add(detalles, "AVISO", "Stock", orden, w)

        pdf_path = str(r.get("pdf_path") or "").strip()
        if pdf_path:
            try:
                pdf_resuelto = resolver_ruta_archivo_generado(pdf_path, source=self, kind="pdf", search=False)
                if not os.path.exists(pdf_resuelto):
                    _os_diag_add(detalles, "AVISO", "PDF", orden, f"El PDF registrado no existe o no está accesible: {pdf_path}")
            except Exception:
                _os_diag_add(detalles, "AVISO", "PDF", orden, f"No se pudo verificar el PDF registrado: {pdf_path}")
        else:
            _os_diag_add(detalles, "AVISO", "PDF", orden, "La orden no tiene PDF registrado.")

        for adj in _os_adjuntos_normalize(r.get("adjuntos")):
            ap = str(adj.get("path") or "").strip()
            if ap:
                try:
                    if not os.path.exists(ap):
                        _os_diag_add(detalles, "AVISO", "Adjuntos", orden, f"Adjunto no encontrado: {adj.get('nombre','')} | {ap}")
                except Exception:
                    _os_diag_add(detalles, "AVISO", "Adjuntos", orden, f"No se pudo verificar adjunto: {adj.get('nombre','')} | {ap}")

        cc = r.get("cuenta_corriente") if isinstance(r.get("cuenta_corriente"), dict) else {}
        cc_aplicado = bool(cc.get("aplicado")) if isinstance(cc, dict) else False
        cc_linked = _os_diag_ctacte_linked_count(self, uid)
        no_afecta = _os_no_afectar_cuenta_corriente(r)
        if no_afecta and cc_aplicado:
            _os_diag_add(detalles, "ERROR", "Cuenta corriente", orden, "Está marcada como 'No afectar cuenta corriente', pero figura como aplicada en cuenta corriente.")
        if no_afecta and cc_linked > 0:
            _os_diag_add(detalles, "ERROR", "Cuenta corriente", orden, f"Está marcada como 'No afectar cuenta corriente', pero se encontraron {cc_linked} cargo(s) vinculados en resumen.")
        if (not no_afecta) and abs(total) > 0.05 and not cc_aplicado:
            estado_cc = str(cc.get("estado") or "SIN DATOS") if isinstance(cc, dict) else "SIN DATOS"
            _os_diag_add(detalles, "AVISO", "Cuenta corriente", orden, f"La orden tiene total pero no figura aplicada en cuenta corriente. Estado: {estado_cc}.")
        if cc_aplicado and cc_linked == 0:
            _os_diag_add(detalles, "AVISO", "Cuenta corriente", orden, "Figura aplicada en cuenta corriente, pero no se encontró el ítem vinculado en Resúmenes.")
        if cc_linked > 1:
            _os_diag_add(detalles, "ERROR", "Cuenta corriente", orden, f"Hay {cc_linked} cargos vinculados a la misma orden en Resúmenes. Puede ser duplicación.")

        refs = _os_facturacion_refs(r)
        if _os_facturacion_estado(r) == "Facturada" and not refs:
            _os_diag_add(detalles, "AVISO", "Facturación", orden, "Figura como facturada, pero no tiene factura vinculada detallada.")
        for ref in refs:
            rpdf = str(ref.get("pdf_path") or "").strip()
            if rpdf:
                try:
                    if not os.path.exists(rpdf):
                        _os_diag_add(detalles, "AVISO", "Facturación", orden, f"PDF de factura vinculada no encontrado: {rpdf}")
                except Exception:
                    _os_diag_add(detalles, "AVISO", "Facturación", orden, f"No se pudo verificar PDF de factura vinculada: {rpdf}")

    errores = sum(1 for d in detalles if d.get("nivel") == "ERROR")
    avisos = sum(1 for d in detalles if d.get("nivel") == "AVISO")
    ok = max(0, len(items) - len({d.get("orden") for d in detalles if d.get("orden") and d.get("orden") != "-"}))
    return {
        "generado_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "total_ordenes": len(items),
        "errores": errores,
        "avisos": avisos,
        "ok_aproximadas": ok,
        "detalles": detalles,
    }


def _os_diag_texto(info: dict[str, Any]) -> str:
    detalles = list((info or {}).get("detalles") or [])
    lines: list[str] = []
    lines.append("DIAGNÓSTICO TÉCNICO - ÓRDENES DE SERVICIO")
    lines.append(f"Generado: {(info or {}).get('generado_at','')}")
    lines.append("")
    lines.append(f"Órdenes revisadas: {(info or {}).get('total_ordenes', 0)}")
    lines.append(f"Errores críticos: {(info or {}).get('errores', 0)}")
    lines.append(f"Avisos / revisar: {(info or {}).get('avisos', 0)}")
    lines.append("")
    if not detalles:
        lines.append("Resultado: no se detectaron problemas en los controles técnicos principales.")
        lines.append("")
        lines.append("Controles realizados:")
    else:
        lines.append("Detalle de problemas detectados:")
        for d in detalles:
            lines.append(f"- [{d.get('nivel','')}] {d.get('area','')} | {d.get('orden','-')} | {d.get('mensaje','')}")
        lines.append("")
        lines.append("Controles realizados:")
    lines.extend([
        "- UID interno y número de orden.",
        "- Duplicados de UID y número.",
        "- Cliente cargado.",
        "- Estado normalizado.",
        "- Totales contra repuestos, mano de obra e IVA.",
        "- Repuestos con código y existencia en Productos.",
        "- Movimientos / avisos de stock registrados en la orden.",
        "- PDF de orden registrado y accesible.",
        "- Adjuntos registrados y accesibles.",
        "- Coherencia con cuenta corriente / resúmenes.",
        "- Coherencia de facturación vinculada y PDF de factura.",
    ])
    return "\n".join(lines)


def _os_diag_refresh(self) -> None:
    try:
        info = _os_diag_calcular(self)
        self.os_diag_last_info = info
    except Exception as exc:
        info = {"generado_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "total_ordenes": 0, "errores": 1, "avisos": 0, "detalles": [{"nivel": "ERROR", "area": "Diagnóstico", "orden": "-", "mensaje": f"No se pudo ejecutar el diagnóstico: {type(exc).__name__}: {exc}"}]}
        self.os_diag_last_info = info
    try:
        self.os_diag_resumen_var.set(
            f"Órdenes: {info.get('total_ordenes', 0)} | Errores: {info.get('errores', 0)} | Avisos: {info.get('avisos', 0)} | Generado: {info.get('generado_at','')}"
        )
    except Exception:
        pass
    try:
        txt = getattr(self, "os_diag_text", None)
        if txt is not None:
            txt.configure(state="normal")
            txt.delete("1.0", "end")
            txt.insert("1.0", _os_diag_texto(info))
            txt.configure(state="disabled")
    except Exception:
        pass
    try:
        tv = getattr(self, "os_diag_tree", None)
        if tv is not None:
            for iid in tv.get_children():
                tv.delete(iid)
            for idx, d in enumerate(list(info.get("detalles") or []), start=1):
                tv.insert("", "end", iid=str(idx), values=(d.get("nivel", ""), d.get("area", ""), d.get("orden", ""), d.get("mensaje", "")))
    except Exception:
        pass


def _os_diag_export_txt(self, open_file: bool = True) -> None:
    try:
        info = getattr(self, "os_diag_last_info", None)
        if not isinstance(info, dict):
            info = _os_diag_calcular(self)
            self.os_diag_last_info = info
        path = _os_diag_txt_path()
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(_os_diag_texto(info))
            fh.write("\n")
        if open_file:
            _open_path(path)
        messagebox.showinfo("Diagnóstico de órdenes", f"Diagnóstico guardado correctamente.\n\n{path}", parent=getattr(self, "os_tab_frame", None))
    except Exception as exc:
        messagebox.showerror("Diagnóstico de órdenes", f"No se pudo guardar el diagnóstico.\n\n{type(exc).__name__}: {exc}", parent=getattr(self, "os_tab_frame", None))


def _os_diag_open_folder(self) -> None:
    try:
        _open_path(_os_diag_folder())
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Reportes / resumen operativo de Órdenes de servicio
# ---------------------------------------------------------------------------

def _os_parse_fecha_valor(value: Any):
    """Convierte fechas habituales del sistema a datetime.date.

    Se usa sólo para filtros/reportes. Si una fecha viene vacía o en formato no
    reconocido, devuelve None para no romper órdenes viejas.
    """
    txt = str(value or "").strip()
    if not txt:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(txt[:10], fmt).date()
        except Exception:
            pass
    try:
        return datetime.fromisoformat(txt).date()
    except Exception:
        return None


def _os_reportes_filtros_texto(self) -> str:
    partes: list[str] = []
    try:
        desde = str(self.os_rep_desde_var.get() or "").strip()
    except Exception:
        desde = ""
    try:
        hasta = str(self.os_rep_hasta_var.get() or "").strip()
    except Exception:
        hasta = ""
    try:
        cliente = str(self.os_rep_cliente_var.get() or "").strip()
    except Exception:
        cliente = ""
    try:
        estado = str(self.os_rep_estado_var.get() or "Todos").strip() or "Todos"
    except Exception:
        estado = "Todos"
    try:
        fact = str(self.os_rep_facturacion_var.get() or "Todos").strip() or "Todos"
    except Exception:
        fact = "Todos"
    if desde:
        partes.append(f"desde {desde}")
    if hasta:
        partes.append(f"hasta {hasta}")
    if cliente:
        partes.append(f"cliente {cliente}")
    if estado and estado.casefold() != "todos":
        partes.append(f"estado {estado}")
    if fact and fact.casefold() != "todos":
        partes.append(f"facturación {fact}")
    return "; ".join(partes) if partes else "sin filtros"


def _os_reportes_filtered_records(self) -> list[dict[str, Any]]:
    data = _os_ensure_data(self)
    items = [r for r in list(data.get("items") or []) if isinstance(r, dict)]

    try:
        desde = _os_parse_fecha_valor(self.os_rep_desde_var.get())
    except Exception:
        desde = None
    try:
        hasta = _os_parse_fecha_valor(self.os_rep_hasta_var.get())
    except Exception:
        hasta = None
    if desde or hasta:
        filtrados = []
        for r in items:
            f = _os_parse_fecha_valor(r.get("fecha"))
            if f is None:
                # Órdenes viejas con fecha rara: sólo se excluyen si se está
                # filtrando por fecha para evitar resultados engañosos.
                continue
            if desde and f < desde:
                continue
            if hasta and f > hasta:
                continue
            filtrados.append(r)
        items = filtrados

    try:
        cliente = str(self.os_rep_cliente_var.get() or "").strip()
    except Exception:
        cliente = ""
    if cliente:
        items = [r for r in items if _os_hist_cliente_filter_match(r, cliente)]

    try:
        estado = str(self.os_rep_estado_var.get() or "Todos").strip() or "Todos"
    except Exception:
        estado = "Todos"
    if estado.casefold() != "todos":
        estado_norm = _os_estado_normalizar(estado)
        items = [r for r in items if _os_estado_normalizar(r.get("estado")) == estado_norm]

    try:
        fact = str(self.os_rep_facturacion_var.get() or "Todos").strip() or "Todos"
    except Exception:
        fact = "Todos"
    fact_cf = fact.casefold()
    if fact_cf in ("facturadas", "facturada"):
        items = [r for r in items if _os_facturacion_estado(r) == "Facturada"]
    elif fact_cf in ("no facturadas", "no facturada"):
        items = [r for r in items if _os_facturacion_estado(r) != "Facturada"]

    return sorted(items, key=lambda r: (str(r.get("fecha") or ""), str(r.get("numero") or "")), reverse=True)


def _os_reportes_acumular(bucket: dict[str, dict[str, Any]], clave: str, record: dict[str, Any]) -> None:
    key = str(clave or "Sin dato").strip() or "Sin dato"
    row = bucket.setdefault(key, {"cantidad": 0, "importe": 0.0, "iva": 0.0, "total": 0.0})
    row["cantidad"] = int(row.get("cantidad", 0) or 0) + 1
    row["importe"] = float(row.get("importe", 0) or 0) + _safe_float(record.get("importe"), 0.0)
    row["iva"] = float(row.get("iva", 0) or 0) + _safe_float(record.get("iva_monto"), 0.0)
    row["total"] = float(row.get("total", 0) or 0) + _safe_float(record.get("total"), 0.0)


def _os_reportes_calcular(self) -> dict[str, Any]:
    records = _os_reportes_filtered_records(self)
    total_importe = sum(_safe_float(r.get("importe"), 0.0) for r in records)
    total_iva = sum(_safe_float(r.get("iva_monto"), 0.0) for r in records)
    total_general = sum(_safe_float(r.get("total"), 0.0) for r in records)
    mano_obra_total = sum(_safe_float(r.get("mano_obra_precio"), 0.0) for r in records)
    repuestos_total = 0.0
    adjuntos_total = 0
    stock_insuficiente = 0
    no_afecta_ctacte = 0
    pendientes = 0

    por_estado: dict[str, dict[str, Any]] = {}
    por_facturacion: dict[str, dict[str, Any]] = {}
    por_cliente: dict[str, dict[str, Any]] = {}
    repuestos: dict[str, dict[str, Any]] = {}

    for r in records:
        estado = _os_estado_normalizar(r.get("estado"))
        fact = _os_facturacion_estado(r)
        cliente = str(r.get("cliente") or "Sin cliente").strip() or "Sin cliente"
        _os_reportes_acumular(por_estado, estado, r)
        _os_reportes_acumular(por_facturacion, fact, r)
        _os_reportes_acumular(por_cliente, cliente, r)
        if estado not in ("Entregada", "Anulada"):
            pendientes += 1
        if _os_no_afectar_cuenta_corriente(r):
            no_afecta_ctacte += 1
        try:
            adjuntos_total += _os_adjuntos_count(r)
        except Exception:
            pass
        stock = r.get("stock") if isinstance(r.get("stock"), dict) else {}
        if list(stock.get("insuficientes") or []):
            stock_insuficiente += 1
        for rep in list(r.get("repuestos") or []):
            if not isinstance(rep, dict):
                continue
            codigo = str(rep.get("codigo") or "").strip()
            desc = str(rep.get("descripcion") or "").strip()
            clave = (codigo + " | " + desc).strip(" |") or "Repuesto sin código/descr."
            row = repuestos.setdefault(clave, {"cantidad": 0.0, "total": 0.0, "ordenes": 0})
            row["cantidad"] = float(row.get("cantidad", 0.0) or 0.0) + _safe_float(rep.get("cantidad"), 0.0)
            row["total"] = float(row.get("total", 0.0) or 0.0) + _safe_float(rep.get("total"), 0.0)
            row["ordenes"] = int(row.get("ordenes", 0) or 0) + 1
            repuestos_total += _safe_float(rep.get("total"), 0.0)

    return {
        "records": records,
        "filtros": _os_reportes_filtros_texto(self),
        "totales": {
            "cantidad": len(records),
            "pendientes": pendientes,
            "importe": round(total_importe, 2),
            "iva": round(total_iva, 2),
            "total": round(total_general, 2),
            "repuestos": round(repuestos_total, 2),
            "mano_obra": round(mano_obra_total, 2),
            "adjuntos": adjuntos_total,
            "stock_insuficiente": stock_insuficiente,
            "no_afecta_ctacte": no_afecta_ctacte,
        },
        "por_estado": por_estado,
        "por_facturacion": por_facturacion,
        "por_cliente": por_cliente,
        "repuestos": repuestos,
    }


def _os_reportes_rows(info: dict[str, Any]) -> list[tuple[str, str, str, str, str, str]]:
    rows: list[tuple[str, str, str, str, str, str]] = []
    tot = dict(info.get("totales") or {})
    rows.append(("TOTAL", "Órdenes filtradas", str(int(tot.get("cantidad", 0) or 0)), "$ " + _fmt_money(tot.get("importe", 0)), "$ " + _fmt_money(tot.get("iva", 0)), "$ " + _fmt_money(tot.get("total", 0))))
    rows.append(("TOTAL", "Órdenes pendientes", str(int(tot.get("pendientes", 0) or 0)), "", "", ""))
    rows.append(("TOTAL", "Repuestos", "", "$ " + _fmt_money(tot.get("repuestos", 0)), "", ""))
    rows.append(("TOTAL", "Mano de obra", "", "$ " + _fmt_money(tot.get("mano_obra", 0)), "", ""))
    rows.append(("TOTAL", "Órdenes con stock insuficiente confirmado", str(int(tot.get("stock_insuficiente", 0) or 0)), "", "", ""))
    rows.append(("TOTAL", "Órdenes que no afectaron cuenta corriente", str(int(tot.get("no_afecta_ctacte", 0) or 0)), "", "", ""))

    def add_bucket(titulo: str, bucket: dict[str, dict[str, Any]], limit: int | None = None):
        ordenado = sorted(bucket.items(), key=lambda kv: (float((kv[1] or {}).get("total", 0) or 0), int((kv[1] or {}).get("cantidad", 0) or 0)), reverse=True)
        if limit is not None:
            ordenado = ordenado[:limit]
        for k, v in ordenado:
            rows.append((titulo, str(k), str(int(v.get("cantidad", 0) or 0)), "$ " + _fmt_money(v.get("importe", 0)), "$ " + _fmt_money(v.get("iva", 0)), "$ " + _fmt_money(v.get("total", 0))))

    add_bucket("ESTADO", dict(info.get("por_estado") or {}))
    add_bucket("FACTURACIÓN", dict(info.get("por_facturacion") or {}))
    add_bucket("CLIENTES", dict(info.get("por_cliente") or {}), limit=50)

    repuestos = dict(info.get("repuestos") or {})
    orden_rep = sorted(repuestos.items(), key=lambda kv: (float((kv[1] or {}).get("total", 0) or 0), float((kv[1] or {}).get("cantidad", 0) or 0)), reverse=True)[:80]
    for k, v in orden_rep:
        rows.append(("REPUESTOS", str(k), _fmt_money(v.get("cantidad", 0)), "$ " + _fmt_money(v.get("total", 0)), "", f"{int(v.get('ordenes', 0) or 0)} orden(es)"))
    return rows


def _os_reportes_texto(info: dict[str, Any]) -> str:
    tot = dict(info.get("totales") or {})
    lines: list[str] = []
    lines.append("REPORTE DE ÓRDENES DE SERVICIO")
    lines.append(f"Generado: {_now_iso()}")
    lines.append(f"Filtros: {info.get('filtros', 'sin filtros')}")
    lines.append("")
    lines.append(f"Órdenes filtradas: {int(tot.get('cantidad', 0) or 0)}")
    lines.append(f"Pendientes operativas: {int(tot.get('pendientes', 0) or 0)}")
    lines.append(f"Importe neto: $ {_fmt_money(tot.get('importe', 0))}")
    lines.append(f"IVA: $ {_fmt_money(tot.get('iva', 0))}")
    lines.append(f"TOTAL: $ {_fmt_money(tot.get('total', 0))}")
    lines.append(f"Total repuestos: $ {_fmt_money(tot.get('repuestos', 0))}")
    lines.append(f"Total mano de obra: $ {_fmt_money(tot.get('mano_obra', 0))}")
    lines.append(f"Adjuntos registrados: {int(tot.get('adjuntos', 0) or 0)}")
    lines.append(f"Con stock insuficiente confirmado: {int(tot.get('stock_insuficiente', 0) or 0)}")
    lines.append(f"No afectaron cuenta corriente: {int(tot.get('no_afecta_ctacte', 0) or 0)}")
    lines.append("")
    for titulo, bucket_name in (("POR ESTADO", "por_estado"), ("POR FACTURACIÓN", "por_facturacion")):
        lines.append(titulo)
        bucket = dict(info.get(bucket_name) or {})
        if not bucket:
            lines.append("- Sin datos")
        for k, v in sorted(bucket.items(), key=lambda kv: float((kv[1] or {}).get("total", 0) or 0), reverse=True):
            lines.append(f"- {k}: {int(v.get('cantidad', 0) or 0)} orden(es) | Total $ {_fmt_money(v.get('total', 0))}")
        lines.append("")
    lines.append("CLIENTES PRINCIPALES")
    clientes = sorted(dict(info.get("por_cliente") or {}).items(), key=lambda kv: float((kv[1] or {}).get("total", 0) or 0), reverse=True)[:20]
    if not clientes:
        lines.append("- Sin datos")
    for k, v in clientes:
        lines.append(f"- {k}: {int(v.get('cantidad', 0) or 0)} orden(es) | Total $ {_fmt_money(v.get('total', 0))}")
    lines.append("")
    lines.append("REPUESTOS MÁS USADOS / FACTURADOS")
    reps = sorted(dict(info.get("repuestos") or {}).items(), key=lambda kv: (float((kv[1] or {}).get("total", 0) or 0), float((kv[1] or {}).get("cantidad", 0) or 0)), reverse=True)[:20]
    if not reps:
        lines.append("- Sin repuestos")
    for k, v in reps:
        lines.append(f"- {k}: cant. {_fmt_money(v.get('cantidad', 0))} | Total $ {_fmt_money(v.get('total', 0))}")
    return "\n".join(lines)


def _os_reportes_refresh(self) -> None:
    tv = getattr(self, "os_rep_tree", None)
    txt = getattr(self, "os_rep_text", None)
    if tv is None and txt is None:
        return
    try:
        info = _os_reportes_calcular(self)
        rows = _os_reportes_rows(info)
        if tv is not None:
            for iid in tv.get_children():
                tv.delete(iid)
            for idx, row in enumerate(rows):
                tv.insert("", "end", iid=f"rep_{idx}", values=row)
        if txt is not None:
            txt.configure(state="normal")
            txt.delete("1.0", "end")
            txt.insert("1.0", _os_reportes_texto(info))
            txt.configure(state="disabled")
        try:
            self.os_rep_last_info = info
        except Exception:
            pass
    except Exception as exc:
        try:
            messagebox.showwarning("Reportes de órdenes", f"No se pudo actualizar el reporte.\n\n{type(exc).__name__}: {exc}", parent=getattr(self, "os_tab_frame", None))
        except Exception:
            pass


def _os_reportes_clear(self) -> None:
    try:
        self.os_rep_desde_var.set("")
        self.os_rep_hasta_var.set("")
        self.os_rep_cliente_var.set("")
        self.os_rep_estado_var.set("Todos")
        self.os_rep_facturacion_var.set("Todos")
    except Exception:
        pass
    _os_reportes_refresh(self)


def _os_reportes_on_cliente_keyrelease(self, event=None) -> None:
    try:
        combo = getattr(self, "os_rep_cliente_combo", None)
        texto = str(getattr(self, "os_rep_cliente_var", tk.StringVar(value="")).get() or "")
        if combo is not None:
            combo.configure(values=_os_hist_cliente_combo_values(self, texto))
    except Exception:
        pass


def _os_reporte_pdf_path() -> str:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder = os.path.join(_carpeta_os(), "REPORTES")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"Reporte_Ordenes_Servicio_{stamp}.pdf")


def _os_reportes_export_pdf(self, open_pdf: bool = True) -> None:
    try:
        info = _os_reportes_calcular(self)
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image

        def esc(sv: Any) -> str:
            return str(sv or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

        path = _os_reporte_pdf_path()
        doc = SimpleDocTemplate(path, pagesize=A4, rightMargin=12 * mm, leftMargin=12 * mm, topMargin=10 * mm, bottomMargin=12 * mm)
        styles = getSampleStyleSheet()
        normal = ParagraphStyle("OSRepNormal", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10)
        small = ParagraphStyle("OSRepSmall", parent=styles["Normal"], fontName="Helvetica", fontSize=7, leading=9)
        title = ParagraphStyle("OSRepTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=14, leading=16)
        story: list[Any] = []

        logo_cell: Any = ""
        try:
            logo_path = _cfg_value("ruta_recurso", lambda x: os.path.join(_base_dir(), x))(_cfg_value("LOGO_ARCHIVO", "logo_varitambo.png"))
            if logo_path and os.path.exists(logo_path):
                logo_cell = Image(logo_path, width=42 * mm, height=14 * mm, kind="proportional")
        except Exception:
            logo_cell = ""
        empresa_nombre = _cfg_value("EMPRESA_NOMBRE", "VARITAMBO")
        header = Table([[logo_cell, Paragraph(f"<b>{esc(empresa_nombre)}</b><br/>Reporte operativo de órdenes de servicio<br/>Generado: {esc(_now_iso())}<br/>Filtros: {esc(info.get('filtros','sin filtros'))}", normal)]], colWidths=[45 * mm, 138 * mm])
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
        story.append(Paragraph("REPORTE DE ÓRDENES DE SERVICIO", title))
        story.append(Spacer(1, 6))

        rows = _os_reportes_rows(info)
        data_pdf = [[Paragraph("Sección", small), Paragraph("Detalle", small), Paragraph("Cant.", small), Paragraph("Importe", small), Paragraph("IVA", small), Paragraph("Total / dato", small)]]
        for sec, det, cant, imp, iva, total in rows[:140]:
            data_pdf.append([Paragraph(esc(sec), small), Paragraph(esc(det), small), Paragraph(esc(cant), small), Paragraph(esc(imp), small), Paragraph(esc(iva), small), Paragraph(esc(total), small)])
        table = Table(data_pdf, colWidths=[24 * mm, 72 * mm, 16 * mm, 24 * mm, 22 * mm, 25 * mm], repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(table)
        if len(rows) > 140:
            story.append(Spacer(1, 6))
            story.append(Paragraph(f"Se muestran las primeras 140 filas del reporte. Filas totales: {len(rows)}.", normal))
        doc.build(story)
        messagebox.showinfo("Reportes de órdenes", f"Reporte generado correctamente.\n\n{path}", parent=getattr(self, "os_tab_frame", None))
        if open_pdf:
            _open_path(path)
    except Exception as exc:
        messagebox.showerror("Reportes de órdenes", f"No se pudo generar el PDF del reporte.\n\n{type(exc).__name__}: {exc}", parent=getattr(self, "os_tab_frame", None))


def _os_reportes_open_folder(self) -> None:
    try:
        folder = os.path.join(_carpeta_os(), "REPORTES")
        os.makedirs(folder, exist_ok=True)
        _open_path(folder)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Historial
# ---------------------------------------------------------------------------

def _os_hist_filtered(self) -> list[dict[str, Any]]:
    data = _os_ensure_data(self)
    items = list(data.get("items") or [])
    text = ""
    try:
        text = str(self.os_hist_buscar_var.get() or "").strip().lower()
    except Exception:
        pass
    estado_filter = "Todos"
    try:
        estado_filter = str(self.os_hist_estado_var.get() or "Todos").strip() or "Todos"
    except Exception:
        estado_filter = "Todos"
    estado_filter_norm = _os_estado_normalizar(estado_filter) if estado_filter and estado_filter.casefold() != "todos" else ""
    if estado_filter_norm:
        items = [r for r in items if _os_estado_normalizar((r or {}).get("estado")) == estado_filter_norm]
    fact_filter = "Todos"
    try:
        fact_filter = str(self.os_hist_facturacion_var.get() or "Todos").strip() or "Todos"
    except Exception:
        fact_filter = "Todos"
    fact_filter_cf = fact_filter.casefold()
    if fact_filter_cf in ("facturadas", "facturada"):
        items = [r for r in items if _os_facturacion_estado(r) == "Facturada"]
    elif fact_filter_cf in ("no facturadas", "no facturada"):
        items = [r for r in items if _os_facturacion_estado(r) != "Facturada"]

    cliente_filter = ""
    try:
        cliente_filter = str(self.os_hist_cliente_var.get() or "").strip()
    except Exception:
        cliente_filter = ""
    # El historial es por cliente: sin un cliente elegido, la grilla debe quedar vacía.
    if not cliente_filter:
        return []
    items = [r for r in items if _os_hist_cliente_filter_match(r, cliente_filter)]

    if text:
        out = []
        for r in items:
            # Búsqueda amplia para Historial: cliente, número, fecha, localidad, tambo,
            # provincia, teléfono, usina, ubicación, importes y contenido de repuestos/mano de obra/observaciones.
            campos = []
            for k in (
                "cliente", "numero", "fecha", "estado",
                "facturacion_estado", "facturado_fecha", "factura_vinculada_tipo", "factura_vinculada_pto_vta", "factura_vinculada_nro", "factura_vinculada_cae",
                "domicilio", "codigo_postal", "localidad",
                "telefono", "provincia", "ubicacion_tambo", "usina_remitente",
                "tambo_numero", "equipo_marca", "unidades_ordeno", "tipo_bomba",
                "tipo_pulsado", "caracteristicas_unidades", "dia_hora",
                "detalle_mano_obra", "observaciones",
            ):
                campos.append(str(r.get(k, "")))
            for k in ("importe", "iva_pct", "iva_monto", "total", "mano_obra_precio"):
                try:
                    campos.append(_fmt_money(r.get(k, 0)))
                except Exception:
                    campos.append(str(r.get(k, "")))
            for rep in list(r.get("repuestos") or []):
                if isinstance(rep, dict):
                    campos.extend(str(rep.get(k, "")) for k in ("codigo", "descripcion", "cantidad", "precio", "total"))
            for adj in _os_adjuntos_normalize(r.get("adjuntos")):
                campos.extend(str(adj.get(k, "")) for k in ("nombre", "path"))
            for conv in list(r.get("comprobantes_generados") or []):
                if isinstance(conv, dict):
                    campos.extend(str(conv.get(k, "")) for k in ("tipo", "detalle", "at", "pdf_path", "numero", "cae"))
            campos.append(_os_facturacion_estado(r))
            campos.append(_os_facturacion_hist_label(r))
            for ref in _os_facturacion_refs(r):
                campos.extend(str(ref.get(k, "")) for k in ("tipo", "pto_vta", "nro", "cae", "estado", "fecha", "pdf_path"))
            hay = " ".join(campos).lower()
            if text in hay:
                out.append(r)
        items = out
    def _orden_cronologico(record: dict[str, Any]) -> tuple[datetime, int, str]:
        """Clave cronológica robusta para fechas dd/mm/aaaa o ISO."""
        raw = str((record or {}).get("fecha") or "").strip()
        fecha_dt = None
        for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
            try:
                fecha_dt = datetime.strptime(raw, fmt)
                break
            except Exception:
                continue
        if fecha_dt is None:
            try:
                fecha_dt = datetime.fromisoformat(raw.replace("Z", "+00:00")).replace(tzinfo=None)
            except Exception:
                fecha_dt = datetime.min
        numero = str((record or {}).get("numero") or "").strip()
        digitos = re.sub(r"\D", "", numero)
        try:
            numero_num = int(digitos) if digitos else 0
        except Exception:
            numero_num = 0
        return (fecha_dt, numero_num, numero)

    return sorted(items, key=_orden_cronologico, reverse=True)


def _os_hist_refresh(self) -> None:
    tv = getattr(self, "os_hist_tree", None)
    if tv is None:
        return
    try:
        for iid in tv.get_children():
            tv.delete(iid)
        self.os_hist_uid_map = {}
        for r in _os_hist_filtered(self):
            uid = str(r.get("uid") or "")
            self.os_hist_uid_map[uid] = r
            tv.insert("", "end", iid=uid, values=(
                r.get("fecha", ""), r.get("numero", ""), _os_estado_normalizar(r.get("estado")),
                _os_facturacion_hist_label(r), r.get("cliente", ""), r.get("localidad", ""), r.get("tambo_numero", ""),
                r.get("mobile_tecnico", "") or "",
                r.get("mobile_device_nombre", "") or "",
                str(_os_adjuntos_count(r) or ""),
                "$ " + _fmt_money(r.get("importe", 0)), _fmt_pct(r.get("iva_pct", 0)) + "%", "$ " + _fmt_money(r.get("total", 0)),
            ))
    except Exception:
        pass
    try:
        _os_reportes_refresh(self)
    except Exception:
        pass


def _os_record_preview_text(record: dict[str, Any]) -> str:
    lines = []
    lines.append(f"ORDEN DE SERVICIO: {record.get('numero','')}")
    lines.append(f"Fecha: {record.get('fecha','')}")
    lines.append(f"Estado: {_os_estado_normalizar(record.get('estado'))}")
    hist_est = list(record.get("estado_historial") or []) if isinstance(record, dict) else []
    if hist_est:
        ult = hist_est[-1] if isinstance(hist_est[-1], dict) else {}
        if ult:
            lines.append(f"Último cambio de estado: {ult.get('desde','')} -> {ult.get('hasta','')} | {ult.get('at','')}")
    lines.append("")
    for key, label in _OS_FORM_FIELDS:
        lines.append(f"{label}: {record.get(key, '')}")
    lines.append("")
    lines.append("DETALLE DE MANO DE OBRA")
    lines.append(str(record.get("detalle_mano_obra") or "-"))
    lines.append(f"Precio mano de obra: $ {_fmt_money(record.get('mano_obra_precio', 0))}")
    lines.append("")
    lines.append("OBSERVACIONES")
    lines.append(str(record.get("observaciones") or "-"))
    lines.append("")
    lines.append(f"Importe: $ {_fmt_money(record.get('importe', 0))}")
    lines.append(f"IVA {_fmt_pct(record.get('iva_pct', 0))}%: $ {_fmt_money(record.get('iva_monto', 0))}")
    lines.append(f"TOTAL: $ {_fmt_money(record.get('total', 0))}")
    adj_warnings = list(record.get("adjuntos_warnings") or []) if isinstance(record, dict) else []
    if adj_warnings:
        lines.append("")
        lines.append("Avisos de adjuntos:")
        for w in adj_warnings:
            lines.append(f"- {w}")
    lines.append("")
    stock = record.get("stock") if isinstance(record.get("stock"), dict) else {}
    movs = list(stock.get("movimientos") or [])
    warnings = list(stock.get("warnings") or [])
    insuficientes = list(stock.get("insuficientes") or [])
    lines.append("")
    lines.append("STOCK")
    if movs:
        lines.append(f"Movimientos descontados: {len(movs)}")
        for m in movs:
            lines.append(f"- {m.get('codigo','')} | Cant: {_fmt_money(m.get('cantidad',0))} | Mov: {m.get('movimiento_id','')}")
    else:
        lines.append("Sin movimientos de stock aplicados.")
    if insuficientes:
        lines.append("Stock insuficiente confirmado:")
        for aviso in insuficientes:
            lines.append(f"- {_os_stock_insuficiente_linea(aviso)}")
    warnings_visibles = [w for w in warnings if not str(w).startswith("STOCK INSUFICIENTE CONFIRMADO:")]
    if warnings_visibles:
        lines.append("Avisos:")
        for w in warnings_visibles:
            lines.append(f"- {w}")
    lines.append("")
    cc = record.get("cuenta_corriente") if isinstance(record.get("cuenta_corriente"), dict) else {}
    lines.append("CUENTA CORRIENTE / RESUMEN")
    if _os_no_afectar_cuenta_corriente(record):
        lines.append("Opción manual: NO afectar cuenta corriente / resumen.")
    if cc.get("aplicado"):
        lines.append(
            f"Impactado en resumen: SI | Ítem: {cc.get('item_id','')} | "
            f"Monto: $ {_fmt_money(cc.get('monto', 0))} | IVA: {_fmt_pct(cc.get('iva_pct', 0))}% | "
            f"Total: $ {_fmt_money(cc.get('total', 0))}"
        )
    else:
        estado = str(cc.get("estado") or "SIN DATOS")
        lines.append(f"Impactado en resumen: NO | Estado: {estado}")
    cc_warnings = list(cc.get("warnings") or []) if isinstance(cc, dict) else []
    if cc_warnings:
        lines.append("Avisos de cuenta corriente:")
        for w in cc_warnings:
            lines.append(f"- {w}")
    fact_refs = _os_facturacion_refs(record)
    lines.append("")
    lines.append("FACTURACIÓN")
    if _os_facturacion_estado(record) == "Facturada" and fact_refs:
        lines.append(f"Facturada: SI | Comprobantes vinculados: {len(fact_refs)}")
        for ref in fact_refs[-10:]:
            comp = f"{ref.get('tipo','Factura')} {ref.get('pto_vta','')}-{ref.get('nro','')}".strip()
            linea = f"- {comp} | Fecha: {ref.get('fecha','')} | Estado: {ref.get('estado','')} | Total: $ {_fmt_money(ref.get('total', 0))}"
            cae = str(ref.get("cae") or "").strip()
            if cae:
                linea += f" | CAE: {cae}"
            pdf_ref = str(ref.get("pdf_path") or "").strip()
            if pdf_ref:
                linea += f" | PDF: {pdf_ref}"
            lines.append(linea)
    else:
        lines.append("Facturada: NO")
    convs = list(record.get("comprobantes_generados") or []) if isinstance(record, dict) else []
    lines.append("")
    lines.append("COMPROBANTES / ACCIONES GENERADAS")
    if convs:
        for conv in convs[-12:]:
            if not isinstance(conv, dict):
                continue
            linea = f"- {conv.get('tipo','')} | {conv.get('at','')}"
            detalle = str(conv.get("detalle") or "").strip()
            if detalle:
                linea += f" | {detalle}"
            pdf = str(conv.get("pdf_path") or "").strip()
            if pdf:
                linea += f" | {pdf}"
            lines.append(linea)
    else:
        lines.append("Sin acciones comerciales generadas desde esta orden.")
    lines.append("")
    lines.append(f"PDF: {record.get('pdf_path','') or '-'}")
    return "\n".join(lines)


def _os_hist_selected_record(self) -> dict[str, Any] | None:
    try:
        sel = self.os_hist_tree.selection()
        if not sel:
            return None
        uid = str(sel[0])
        return dict(getattr(self, "os_hist_uid_map", {}).get(uid) or {})
    except Exception:
        return None


def _os_hist_selected_records(self) -> list[dict[str, Any]]:
    try:
        sel = list(self.os_hist_tree.selection() or [])
    except Exception:
        sel = []
    out: list[dict[str, Any]] = []
    seen: set[str] = set()
    mapping = getattr(self, "os_hist_uid_map", {}) or {}
    for uid_raw in sel:
        uid = str(uid_raw or "").strip()
        if not uid or uid in seen:
            continue
        seen.add(uid)
        row = mapping.get(uid)
        if isinstance(row, dict):
            out.append(dict(row))
    if not out:
        single = _os_hist_selected_record(self)
        if single:
            out.append(single)
    return out


def _os_hist_on_select(self, event=None) -> None:
    record = _os_hist_selected_record(self)
    if not record:
        return
    # V_FIX_UI_PROFESIONAL: encabezado corto + tablas de repuestos/adjuntos,
    # en vez de tener que leerlos dentro del bloque de texto.
    try:
        cliente = str(record.get("cliente") or "").split("| CUIT:", 1)[0].strip()
        header = (
            f"OS {record.get('numero','')}  |  {cliente or 'Sin cliente'}  |  "
            f"{record.get('fecha','')}  |  {_os_estado_normalizar(record.get('estado'))}  |  "
            f"{_os_facturacion_estado(record)}  |  TOTAL: $ {_fmt_money(record.get('total', 0))}"
        )
        self.os_hist_preview_header_var.set(header)
    except Exception:
        pass
    try:
        rep_tv = self.os_hist_repuestos_tv
        rep_tv.delete(*rep_tv.get_children())
        repuestos = list(record.get("repuestos") or [])
        if not repuestos:
            rep_tv.insert("", "end", values=("-", "Sin repuestos cargados", "", "", ""))
        for r in repuestos:
            rep_tv.insert("", "end", values=(
                r.get("codigo", ""), r.get("descripcion", ""),
                _fmt_money(r.get("cantidad", 0)), f"$ {_fmt_money(r.get('precio', 0))}",
                f"$ {_fmt_money(r.get('total', 0))}",
            ))
    except Exception:
        pass
    try:
        adj_tv = self.os_hist_adjuntos_tv
        adj_tv.delete(*adj_tv.get_children())
        adjuntos = _os_adjuntos_normalize(record.get("adjuntos"))
        if not adjuntos:
            adj_tv.insert("", "end", values=("Sin adjuntos registrados", "", ""))
        for adj in adjuntos:
            adj_tv.insert("", "end", values=(
                adj.get("nombre", ""), _os_format_file_size(adj.get("size_bytes", 0)),
                str(adj.get("path") or ""),
            ))
    except Exception:
        pass
    try:
        self.os_hist_preview.configure(state="normal")
        self.os_hist_preview.delete("1.0", "end")
        self.os_hist_preview.insert("1.0", _os_record_preview_text(record))
        self.os_hist_preview.configure(state="disabled")
    except Exception:
        pass


def _os_hist_open_pdf(self) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        return
    path = str(r.get("pdf_path") or "").strip()
    path = resolver_ruta_archivo_generado(path, source=self, kind="pdf", search=True)
    if not path or not os.path.exists(path):
        messagebox.showwarning("Órdenes de servicio", "No se encontró el PDF de esta orden.")
        return
    _open_path(path)


def _os_hist_open_folder(self) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        return
    path = str(r.get("pdf_path") or "").strip()
    path = resolver_ruta_archivo_generado(path, source=self, kind="pdf", search=True)
    folder = os.path.dirname(path) if path else _carpeta_os()
    if folder and os.path.exists(folder):
        _open_path(folder)


def _os_load_record_into_form(self, record: dict[str, Any]) -> None:
    try:
        self.os_record_uid = str(record.get("uid") or "")
        try:
            self.os_vars["numero"].set(str(record.get("numero") or ""))
        except Exception:
            pass
        try:
            self.os_vars["estado"].set(_os_estado_normalizar(record.get("estado")))
        except Exception:
            pass
        try:
            self.os_vars["garantia_estado"].set(OS_GARANTIA_DEFAULT)
            self.os_vars["garantia_referencia"].set("")
            self.os_vars["garantia_observaciones"].set("")
        except Exception:
            pass
        try:
            if hasattr(self, "os_no_afectar_ctacte_var"):
                self.os_no_afectar_ctacte_var.set(_os_no_afectar_cuenta_corriente(record))
        except Exception:
            pass
        for key, _label in _OS_FORM_FIELDS:
            self.os_vars[key].set(str(record.get(key) or ""))
        self.os_vars["iva_pct"].set(_fmt_pct(record.get("iva_pct", 21)).replace(",", "."))
        self.os_vars["mano_obra_precio"].set(_fmt_money(record.get("mano_obra_precio", 0)))
        self.os_repuestos = _deepcopy(list(record.get("repuestos") or []))
        self.os_adjuntos = _os_adjuntos_normalize(record.get("adjuntos"))
        try:
            _os_adjuntos_refresh(self)
        except Exception:
            pass
        self.os_detalle_mano_obra_text.delete("1.0", "end")
        self.os_detalle_mano_obra_text.insert("1.0", str(record.get("detalle_mano_obra") or ""))
        self.os_observaciones_text.delete("1.0", "end")
        self.os_observaciones_text.insert("1.0", str(record.get("observaciones") or ""))
        _os_repuestos_refresh(self)
        _os_recalcular_totales(self)
        _os_update_edit_mode(self)
        try:
            self.os_nb.select(self.os_tab_nueva)
        except Exception:
            pass
    except Exception:
        pass


def _os_hist_load_selected_to_form(self) -> None:
    r = _os_hist_selected_record(self)
    if r:
        _os_load_record_into_form(self, r)


def _os_hist_duplicate_selected_to_form(self) -> None:
    """Carga una orden histórica como borrador nuevo.

    No modifica la orden original y no descuenta stock hasta que el usuario
    guarde la nueva orden. Se limpian UID, número, PDF y datos de stock para
    evitar duplicaciones de movimientos o archivos anteriores.
    """
    r = _os_hist_selected_record(self)
    if not r:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una orden para duplicar.")
        return
    try:
        nuevo = _deepcopy(r)
        if not isinstance(nuevo, dict):
            return
        nuevo["uid"] = ""
        nuevo["numero"] = ""
        nuevo["fecha"] = _today_str()
        nuevo["estado"] = OS_ESTADO_DEFAULT
        nuevo["estado_historial"] = []
        nuevo["garantia_estado"] = OS_GARANTIA_DEFAULT
        nuevo["garantia_referencia"] = ""
        nuevo["garantia_observaciones"] = ""
        nuevo["garantia_historial"] = []
        nuevo["no_afectar_cuenta_corriente"] = False
        nuevo["pdf_path"] = ""
        nuevo["adjuntos"] = []
        nuevo["adjuntos_carpeta"] = ""
        nuevo["adjuntos_warnings"] = []
        nuevo.pop("stock", None)
        nuevo.pop("cuenta_corriente", None)
        nuevo.pop("creado_at", None)
        nuevo.pop("actualizado_at", None)
        repuestos = []
        for rep in list(nuevo.get("repuestos") or []):
            if not isinstance(rep, dict):
                continue
            rr = _deepcopy(rep)
            for k in ("producto_id", "stock_aplicado", "stock_mov_id"):
                try:
                    rr.pop(k, None)
                except Exception:
                    pass
            repuestos.append(rr)
        nuevo["repuestos"] = repuestos

        _os_load_record_into_form(self, nuevo)
        try:
            self.os_record_uid = ""
            self.os_vars["numero"].set("")
            _os_update_edit_mode(self)
        except Exception:
            pass
        messagebox.showinfo(
            "Órdenes de servicio",
            "La orden se cargó como nueva.\n\n"
            "Revisá los datos y guardá para generar un nuevo número, PDF y descuento de stock.",
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo duplicar la orden.\n\n{exc}")


def _os_hist_regenerate_pdf(self) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        return
    try:
        path = _os_pdf_path(r, self)
        _os_make_pdf(self, r, path)
        r["pdf_path"] = path
        ctacte_result = _os_ctacte_sync_record(self, r)
        data = _os_ensure_data(self)
        items = list(data.get("items") or [])
        for i, old in enumerate(items):
            if str(old.get("uid") or "") == str(r.get("uid") or ""):
                items[i] = r
                break
        data["items"] = items
        setattr(self, "ordenes_servicio", data)
        if (ctacte_result or {}).get("changed"):
            _os_persist_data_stock(
                self,
                data,
                include_resumenes=True,
                include_clientes=bool((ctacte_result or {}).get("clientes_changed")),
            )
        else:
            _os_save_data(self)
        _os_register_generated_pdf(self, r, path)
        _os_hist_refresh(self)
        messagebox.showinfo("Órdenes de servicio", f"PDF regenerado correctamente.\n\n{path}")
    except Exception as exc:
        messagebox.showerror("Órdenes de servicio", f"No se pudo regenerar el PDF.\n\n{exc}")

def _os_hist_delete_selected(self) -> None:
    """Elimina una orden desde Historial y revierte su impacto de stock.

    No borra físicamente el PDF generado: lo deja como respaldo en la carpeta,
    porque borrar archivos definitivos puede ser riesgoso. El registro interno
    sí se elimina y los movimientos de stock vinculados a la orden se revierten.
    """
    r = _os_hist_selected_record(self)
    if not r:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una orden para eliminar.")
        return
    uid = str(r.get("uid") or "").strip()
    numero = str(r.get("numero") or "").strip()
    cliente = str(r.get("cliente") or "").strip()
    if not uid:
        messagebox.showwarning("Órdenes de servicio", "No se pudo identificar la orden seleccionada.")
        return
    try:
        ok = messagebox.askyesno(
            "Órdenes de servicio",
            "¿Eliminar esta orden de servicio?\n\n"
            f"Orden: {numero}\n"
            f"Cliente: {cliente}\n\n"
            "Si tenía repuestos descontados de stock, se devolverán automáticamente.\n"
            "El PDF generado no se borra físicamente de la carpeta.",
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception:
        ok = False
    if not ok:
        return

    data_snapshot = _deepcopy(getattr(self, "ordenes_servicio", None))
    stock_snapshot = _deepcopy(getattr(self, "stock_movimientos", None))
    productos_snapshot = _deepcopy(getattr(self, "productos", None))
    resumenes_snapshot = _deepcopy(getattr(self, "resumenes", None))
    clientes_snapshot = _deepcopy(getattr(self, "clientes", None))
    try:
        removed_movs = _os_stock_remover_orden(self, uid)
        ctacte_removed = _os_ctacte_remove_record(self, r)
        data = _os_ensure_data(self)
        items = [row for row in list(data.get("items") or []) if str((row or {}).get("uid") or "") != uid]
        data["items"] = items
        setattr(self, "ordenes_servicio", data)
        _os_persist_data_stock(self, data, include_resumenes=bool((ctacte_removed or {}).get("changed")))

        try:
            if str(getattr(self, "os_record_uid", "") or "") == uid:
                _os_form_reset(self)
        except Exception:
            pass
        _os_hist_refresh(self)
        try:
            self.os_hist_preview.configure(state="normal")
            self.os_hist_preview.delete("1.0", "end")
            self.os_hist_preview.configure(state="disabled")
            self.os_hist_preview_header_var.set("Seleccioná una orden para ver el detalle.")
            self.os_hist_repuestos_tv.delete(*self.os_hist_repuestos_tv.get_children())
            self.os_hist_adjuntos_tv.delete(*self.os_hist_adjuntos_tv.get_children())
        except Exception:
            pass
        _os_refresh_stock_views(self)
        _os_refresh_resumen_views(self)
        cc_extra = f"\nCargo eliminado de resumen de cuenta: {int((ctacte_removed or {}).get('removed', 0) or 0)}."
        cc_warnings = list((ctacte_removed or {}).get("warnings") or [])
        if cc_warnings:
            cc_extra += "\nAvisos de cuenta corriente:\n- " + "\n- ".join(cc_warnings[:6])
        messagebox.showinfo(
            "Órdenes de servicio",
            f"Orden eliminada correctamente.\n\n{numero or uid}\n\n"
            f"Movimientos de stock revertidos: {len(removed_movs)}." + cc_extra,
            parent=getattr(self, "os_tab_frame", None),
        )
    except Exception as exc:
        try:
            if data_snapshot is not None:
                setattr(self, "ordenes_servicio", data_snapshot)
            if stock_snapshot is not None:
                setattr(self, "stock_movimientos", stock_snapshot)
            if productos_snapshot is not None:
                setattr(self, "productos", productos_snapshot)
            if resumenes_snapshot is not None:
                setattr(self, "resumenes", resumenes_snapshot)
            if clientes_snapshot is not None:
                setattr(self, "clientes", clientes_snapshot)
        except Exception:
            pass
        messagebox.showerror("Órdenes de servicio", f"No se pudo eliminar la orden.\n\n{type(exc).__name__}: {exc}")



def _os_hist_set_estado_selected(self, estado: str) -> None:
    r = _os_hist_selected_record(self)
    if not r:
        messagebox.showwarning("Órdenes de servicio", "Seleccioná una orden para cambiar el estado.")
        return
    uid = str(r.get("uid") or "").strip()
    if not uid:
        messagebox.showwarning("Órdenes de servicio", "No se pudo identificar la orden seleccionada.")
        return
    nuevo_estado = _os_estado_normalizar(estado)
    data_snapshot = _deepcopy(getattr(self, "ordenes_servicio", None))
    try:
        data = _os_ensure_data(self)
        items = list(data.get("items") or [])
        actualizado = None
        for item in items:
            if not isinstance(item, dict):
                continue
            if str(item.get("uid") or "").strip() != uid:
                continue
            estado_anterior = _os_estado_normalizar(item.get("estado"))
            if estado_anterior == nuevo_estado:
                actualizado = item
                break
            hist = list(item.get("estado_historial") or [])
            hist.append({"at": _now_iso(), "desde": estado_anterior, "hasta": nuevo_estado})
            item["estado"] = nuevo_estado
            item["estado_historial"] = hist[-60:]
            item["actualizado_at"] = _now_iso()
            actualizado = item
            break
        if actualizado is None:
            messagebox.showwarning("Órdenes de servicio", "La orden seleccionada ya no existe en el historial.")
            return
        data["items"] = items
        setattr(self, "ordenes_servicio", data)
        _os_save_data(self)
        try:
            if str(getattr(self, "os_record_uid", "") or "").strip() == uid:
                self.os_vars["estado"].set(nuevo_estado)
                _os_update_edit_mode(self)
        except Exception:
            pass
        _os_hist_refresh(self)
        try:
            self.os_hist_tree.selection_set(uid)
            self.os_hist_tree.focus(uid)
            _os_hist_on_select(self)
        except Exception:
            pass
    except Exception as exc:
        try:
            if data_snapshot is not None:
                setattr(self, "ordenes_servicio", data_snapshot)
        except Exception:
            pass
        messagebox.showerror("Órdenes de servicio", f"No se pudo cambiar el estado.\n\n{type(exc).__name__}: {exc}")


def _os_hist_set_garantia_selected(self, garantia: str) -> None:
    """Compatibilidad con bases antiguas: la garantía fue retirada de la interfaz en V119UN2."""
    return None

def _os_hist_context_menu(self):
    """Devuelve/crea el menú contextual del historial de Órdenes de servicio."""
    menu = getattr(self, "os_hist_context_menu", None)
    if menu is not None:
        return menu
    try:
        menu = tk.Menu(getattr(self, "os_tab_frame", None), tearoff=0)
        menu.add_command(label="Modificar en formulario", command=lambda: _os_hist_load_selected_to_form(self))
        menu.add_command(label="Duplicar como nueva", command=lambda: _os_hist_duplicate_selected_to_form(self))
        estado_menu = tk.Menu(menu, tearoff=0)
        for _estado in OS_ESTADOS:
            estado_menu.add_command(label=_estado, command=lambda e=_estado: _os_hist_set_estado_selected(self, e))
        menu.add_cascade(label="Cambiar estado", menu=estado_menu)
        menu.add_separator()
        comercial_menu = tk.Menu(menu, tearoff=0)
        comercial_menu.add_command(label="Preparar factura desde orden(es) seleccionada(s)", command=lambda: _os_hist_preparar_factura(self))
        comercial_menu.add_command(label="Preparar recibo por esta orden", command=lambda: _os_hist_preparar_recibo(self))
        comercial_menu.add_command(label="Generar remito de entrega PDF", command=lambda: _os_hist_generar_remito_entrega(self))
        menu.add_cascade(label="Generar / enviar desde orden", menu=comercial_menu)
        menu.add_separator()
        menu.add_command(label="Abrir PDF", command=lambda: _os_hist_open_pdf(self))
        menu.add_command(label="Abrir factura vinculada / PDF", command=lambda: _os_hist_open_factura_pdf(self))
        menu.add_command(label="Abrir carpeta", command=lambda: _os_hist_open_folder(self))
        menu.add_command(label="Abrir carpeta de adjuntos", command=lambda: _os_hist_open_adjuntos_folder(self))
        menu.add_command(label="Regenerar PDF", command=lambda: _os_hist_regenerate_pdf(self))
        menu.add_separator()
        menu.add_command(label="Eliminar orden", command=lambda: _os_hist_delete_selected(self))
        menu.add_separator()
        menu.add_command(label="Actualizar historial", command=lambda: _os_hist_refresh(self))
        self.os_hist_context_menu = menu
        return menu
    except Exception:
        return None


def _os_hist_show_context_menu(self, event=None) -> str:
    """Selecciona la fila bajo el mouse y muestra el menú contextual del historial."""
    tv = getattr(self, "os_hist_tree", None)
    if tv is None or event is None:
        return "break"
    try:
        rowid = tv.identify_row(event.y)
        if rowid:
            try:
                current_sel = set(tv.selection() or [])
            except Exception:
                current_sel = set()
            # Si se hace clic derecho sobre una fila que ya estaba seleccionada,
            # conserva la selección múltiple para poder preparar una factura
            # desde varias órdenes a la vez.
            if rowid not in current_sel:
                tv.selection_set(rowid)
            tv.focus(rowid)
            _os_hist_on_select(self)
        else:
            return "break"
        menu = _os_hist_context_menu(self)
        if menu is not None:
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                try:
                    menu.grab_release()
                except Exception:
                    pass
    except Exception:
        pass
    return "break"


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------

def _make_scrollable(parent):
    outer = ttk.Frame(parent)
    canvas = tk.Canvas(outer, highlightthickness=0)
    yscroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    inner = ttk.Frame(canvas)
    inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=yscroll.set)
    canvas.pack(side="left", fill="both", expand=True)
    yscroll.pack(side="right", fill="y")
    def _on_canvas_configure(e):
        try:
            canvas.itemconfigure(canvas_window, width=e.width)
        except Exception:
            pass
    canvas.bind("<Configure>", _on_canvas_configure)
    return outer, inner


def _os_crear_tab(self, force: bool = False) -> None:
    if getattr(self, "os_tab_frame", None) is not None:
        return
    if not force and _os_debe_diferir_prelogin(self):
        try:
            self._ordenes_servicio_defer_prelogin = True
        except Exception:
            pass
        return
    _os_ensure_data(self)
    frame = ttk.Frame(self.notebook)
    self.os_tab_frame = frame
    self.notebook.add(frame, text="Órdenes de servicio")

    nb = ttk.Notebook(frame)
    nb.pack(fill="both", expand=True, padx=8, pady=8)
    self.os_nb = nb
    tab_nueva = ttk.Frame(nb)
    tab_hist = ttk.Frame(nb)
    tab_rep = ttk.Frame(nb)
    tab_diag = ttk.Frame(nb)
    self.os_tab_nueva = tab_nueva
    self.os_tab_hist = tab_hist
    self.os_tab_reportes = tab_rep
    self.os_tab_diagnostico = tab_diag
    nb.add(tab_nueva, text="Nueva orden")
    nb.add(tab_hist, text="Historial")
    nb.add(tab_rep, text="Reportes")
    nb.add(tab_diag, text="Diagnóstico")

    _os_crear_subtab_nueva(self, tab_nueva)
    _os_crear_subtab_historial(self, tab_hist)
    _os_crear_subtab_reportes(self, tab_rep)
    _os_crear_subtab_diagnostico(self, tab_diag)
    _os_refresh_cliente_values(self)
    _os_hist_refresh(self)
    _os_reportes_refresh(self)
    _os_diag_refresh(self)
    try:
        crear_mobile = getattr(self, "_crear_tab_mobile", None)
        if callable(crear_mobile):
            crear_mobile()
    except Exception:
        pass


def _os_crear_subtab_nueva(self, parent) -> None:
    outer, body = _make_scrollable(parent)
    outer.pack(fill="both", expand=True)

    self.os_vars = {key: tk.StringVar(value="") for key, _label in _OS_FORM_FIELDS}
    self.os_vars["numero"] = tk.StringVar(value="")
    self.os_vars["estado"] = tk.StringVar(value=OS_ESTADO_DEFAULT)
    self.os_vars["garantia_estado"] = tk.StringVar(value=OS_GARANTIA_DEFAULT)
    self.os_vars["garantia_referencia"] = tk.StringVar(value="")
    self.os_vars["garantia_observaciones"] = tk.StringVar(value="")
    self.os_vars["fecha"].set(_today_str())
    self.os_vars["iva_pct"] = tk.StringVar(value="21")
    self.os_vars["mano_obra_precio"] = tk.StringVar(value="0")
    self.os_no_afectar_ctacte_var = tk.BooleanVar(value=False)
    self.os_total_repuestos_var = tk.StringVar(value="0,00")
    self.os_importe_var = tk.StringVar(value="0,00")
    self.os_iva_monto_var = tk.StringVar(value="0,00")
    self.os_total_var = tk.StringVar(value="0,00")
    self.os_modo_var = tk.StringVar(value="Modo nueva orden")
    self.os_repuestos: list[dict[str, Any]] = []
    self.os_adjuntos: list[dict[str, Any]] = []
    self.os_record_uid = ""

    mode_bar = ttk.Frame(body)
    mode_bar.pack(fill="x", padx=8, pady=(8, 2))
    ttk.Label(mode_bar, textvariable=self.os_modo_var, font=("Segoe UI", 10, "bold")).pack(side="left")
    ttk.Label(mode_bar, text="Estado:").pack(side="left", padx=(18, 4))
    self.os_estado_combo = ttk.Combobox(mode_bar, textvariable=self.os_vars["estado"], values=OS_ESTADOS, width=20, state="readonly")
    self.os_estado_combo.pack(side="left", padx=4)
    ttk.Button(mode_bar, text="Nueva orden / cancelar edición", command=lambda: _os_form_reset(self)).pack(side="right", padx=4)
    ttk.Entry(mode_bar, textvariable=self.os_vars["numero"], width=18).pack(side="right", padx=(4, 0))
    ttk.Label(mode_bar, text="N° orden:").pack(side="right", padx=(12, 0))

    lf = ttk.LabelFrame(body, text="Datos de la orden")
    lf.pack(fill="x", padx=8, pady=(8, 6))
    for i in range(4):
        lf.columnconfigure(i, weight=1)

    for idx, (key, label) in enumerate(_OS_FORM_FIELDS):
        row = idx // 2
        col = (idx % 2) * 2
        ttk.Label(lf, text=label).grid(row=row, column=col, sticky="w", padx=6, pady=3)
        if key == "cliente":
            widget = ttk.Combobox(lf, textvariable=self.os_vars[key], values=[], width=35)
            self.os_cliente_combo = widget
            widget.bind("<<ComboboxSelected>>", lambda e: _os_on_cliente_selected(self, e))
            widget.bind("<KeyRelease>", lambda e: _os_cliente_buscar(self, e))
            widget.bind("<FocusOut>", lambda e: _os_guardar_cliente_desde_form(self))
        else:
            widget = ttk.Entry(lf, textvariable=self.os_vars[key], width=35)
        widget.grid(row=row, column=col + 1, sticky="ew", padx=6, pady=3)


    cc_lf = ttk.LabelFrame(body, text="Cuenta corriente / resumen")
    cc_lf.pack(fill="x", padx=8, pady=(0, 6))
    ttk.Label(
        cc_lf,
        text="Al generar la orden se preguntará automáticamente si debe impactar en Cuenta Corriente.",
    ).pack(side="left", padx=6, pady=4)
    ttk.Label(
        cc_lf,
        text="Desactivado por defecto. Activarlo solo si esta orden no debe generar cargo automático al cliente.",
        foreground="#666666",
    ).pack(side="left", padx=8, pady=4)

    rep_lf = ttk.LabelFrame(body, text="Detalle de repuestos")
    rep_lf.pack(fill="x", padx=8, pady=6)
    self.os_rep_vars = {
        "codigo": tk.StringVar(),
        "descripcion": tk.StringVar(),
        "cantidad": tk.StringVar(value="1"),
        "precio": tk.StringVar(value="0"),
    }
    headers = [("codigo", "Código", 12), ("descripcion", "Descripción", 45), ("cantidad", "Cantidad", 10), ("precio", "Precio", 12)]
    for col, (key, label, width) in enumerate(headers):
        ttk.Label(rep_lf, text=label).grid(row=0, column=col, sticky="w", padx=4, pady=3)
        ent = ttk.Entry(rep_lf, textvariable=self.os_rep_vars[key], width=width)
        ent.grid(row=1, column=col, sticky="ew", padx=4, pady=3)
        if key == "codigo":
            self.os_rep_codigo_entry = ent
            ent.bind("<FocusOut>", lambda e: _os_repuesto_autocompletar_descripcion(self))
            ent.bind("<Return>", lambda e: _os_repuesto_autocompletar_descripcion(self))
            ent.bind("<KeyRelease>", lambda e: _os_repuesto_programar_autodescripcion(self))
            try:
                self.os_rep_vars["codigo"].trace_add("write", lambda *_: _os_repuesto_programar_autodescripcion(self))
            except Exception:
                pass
        rep_lf.columnconfigure(col, weight=1 if key == "descripcion" else 0)
    btns_rep = ttk.Frame(rep_lf)
    btns_rep.grid(row=1, column=4, sticky="w", padx=4, pady=3)
    ttk.Button(btns_rep, text="Agregar", command=lambda: _os_repuesto_add(self)).pack(side="left", padx=2)
    ttk.Button(btns_rep, text="Modificar", command=lambda: _os_repuesto_update_selected(self)).pack(side="left", padx=2)
    ttk.Button(btns_rep, text="Eliminar", command=lambda: _os_repuesto_delete_selected(self)).pack(side="left", padx=2)

    cols = ("codigo", "descripcion", "cantidad", "precio", "total")
    tv = ttk.Treeview(rep_lf, columns=cols, show="headings", height=6)
    self.os_repuestos_tree = tv
    widths = {"codigo": 110, "descripcion": 420, "cantidad": 90, "precio": 110, "total": 120}
    labels = {"codigo": "Código", "descripcion": "Descripción", "cantidad": "Cantidad", "precio": "Precio", "total": "Total"}
    for c in cols:
        tv.heading(c, text=labels[c])
        tv.column(c, width=widths[c], anchor="e" if c in ("cantidad", "precio", "total") else "w")
    tv.grid(row=2, column=0, columnspan=5, sticky="nsew", padx=4, pady=4)
    tv.bind("<<TreeviewSelect>>", lambda e: _os_repuesto_load_selected(self))

    textos = ttk.Frame(body)
    textos.pack(fill="both", expand=False, padx=8, pady=6)
    textos.columnconfigure(0, weight=1)
    textos.columnconfigure(1, weight=1)
    mo = ttk.LabelFrame(textos, text="Detalle de mano de obra / trabajo realizado")
    obs = ttk.LabelFrame(textos, text="Observaciones")
    mo.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
    obs.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
    self.os_detalle_mano_obra_text = tk.Text(mo, height=7, wrap="word")
    self.os_detalle_mano_obra_text.pack(fill="both", expand=True, padx=4, pady=4)
    self.os_observaciones_text = tk.Text(obs, height=7, wrap="word")
    self.os_observaciones_text.pack(fill="both", expand=True, padx=4, pady=4)

    adj_lf = ttk.LabelFrame(body, text="Fotos / archivos adjuntos")
    adj_lf.pack(fill="x", padx=8, pady=6)
    adj_btns = ttk.Frame(adj_lf)
    adj_btns.pack(fill="x", padx=4, pady=(4, 2))
    ttk.Button(adj_btns, text="Agregar foto/archivo", command=lambda: _os_adjuntos_add_files(self)).pack(side="left", padx=2)
    ttk.Button(adj_btns, text="Abrir seleccionado", command=lambda: _os_adjuntos_open_selected(self)).pack(side="left", padx=2)
    ttk.Button(adj_btns, text="Quitar de la orden", command=lambda: _os_adjuntos_remove_selected(self)).pack(side="left", padx=2)
    ttk.Button(adj_btns, text="Abrir carpeta", command=lambda: _os_adjuntos_open_folder_current(self)).pack(side="left", padx=2)
    ttk.Label(adj_btns, text="Los archivos se copian a la carpeta de la orden al guardar. Quitar no borra el archivo físico.", foreground="#666666").pack(side="left", padx=10)
    adj_cols = ("nombre", "tamano", "estado", "ruta")
    adj_tv = ttk.Treeview(adj_lf, columns=adj_cols, show="headings", height=4)
    self.os_adjuntos_tree = adj_tv
    adj_labels = {"nombre": "Archivo", "tamano": "Tamaño", "estado": "Estado", "ruta": "Ruta"}
    adj_widths = {"nombre": 260, "tamano": 80, "estado": 95, "ruta": 520}
    for c in adj_cols:
        adj_tv.heading(c, text=adj_labels[c])
        adj_tv.column(c, width=adj_widths[c], anchor="w")
    adj_tv.pack(fill="x", expand=True, padx=4, pady=(2, 4))
    adj_tv.bind("<Double-1>", lambda e: _os_adjuntos_open_selected(self))

    tot_lf = ttk.LabelFrame(body, text="Importes")
    tot_lf.pack(fill="x", padx=8, pady=6)
    ttk.Label(tot_lf, text="Total repuestos $:").grid(row=0, column=0, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, textvariable=self.os_total_repuestos_var, font=("Segoe UI", 10, "bold")).grid(row=0, column=1, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, text="Mano de obra $:").grid(row=0, column=2, sticky="w", padx=5, pady=4)
    ttk.Entry(tot_lf, textvariable=self.os_vars["mano_obra_precio"], width=12).grid(row=0, column=3, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, text="Importe $:").grid(row=0, column=4, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, textvariable=self.os_importe_var, font=("Segoe UI", 10, "bold")).grid(row=0, column=5, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, text="IVA %:").grid(row=1, column=0, sticky="w", padx=5, pady=4)
    iva = ttk.Combobox(tot_lf, textvariable=self.os_vars["iva_pct"], values=["0", "10.5", "21", "27"], width=8)
    iva.grid(row=1, column=1, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, text="IVA $:").grid(row=1, column=2, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, textvariable=self.os_iva_monto_var, font=("Segoe UI", 10, "bold")).grid(row=1, column=3, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, text="TOTAL $:").grid(row=1, column=4, sticky="w", padx=5, pady=4)
    ttk.Label(tot_lf, textvariable=self.os_total_var, font=("Segoe UI", 12, "bold")).grid(row=1, column=5, sticky="w", padx=5, pady=4)
    for var in (self.os_vars["iva_pct"], self.os_vars["mano_obra_precio"]):
        try:
            var.trace_add("write", lambda *_: _os_recalcular_totales(self))
        except Exception:
            pass

    actions = ttk.Frame(body)
    actions.pack(fill="x", padx=8, pady=(4, 12))
    ttk.Button(actions, text="Guardar y generar PDF", command=lambda: _os_save_and_pdf(self, open_pdf=False)).pack(side="left", padx=4)
    ttk.Button(actions, text="Guardar, generar y abrir PDF", command=lambda: _os_save_and_pdf(self, open_pdf=True)).pack(side="left", padx=4)
    ttk.Button(actions, text="Nueva orden / limpiar", command=lambda: _os_form_reset(self)).pack(side="left", padx=4)

    _os_recalcular_totales(self)


def _os_crear_subtab_historial(self, parent) -> None:
    # V_FIX_UI_PROFESIONAL: layout maestro-detalle igual que Remitos: panel
    # de clientes a la izquierda (buscador + lista), contenido a la derecha
    # (filtros + historial + vista previa estructurada).
    parent.columnconfigure(0, weight=0)
    parent.columnconfigure(1, weight=1)
    parent.rowconfigure(0, weight=1)

    left_panel = ttk.LabelFrame(parent, text="Clientes")
    left_panel.grid(row=0, column=0, sticky="ns", padx=(8, 4), pady=8)
    left_panel.rowconfigure(1, weight=1)
    self.os_hist_cliente_buscar_var = tk.StringVar(value="")
    ttk.Entry(left_panel, textvariable=self.os_hist_cliente_buscar_var, width=26).grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 4))
    listbox_frame = ttk.Frame(left_panel)
    listbox_frame.grid(row=1, column=0, sticky="nsew", padx=6, pady=(0, 6))
    listbox_frame.rowconfigure(0, weight=1)
    self.os_hist_cliente_listbox = tk.Listbox(listbox_frame, exportselection=False, width=30, activestyle="none")
    lb_scroll = ttk.Scrollbar(listbox_frame, orient="vertical", command=self.os_hist_cliente_listbox.yview)
    self.os_hist_cliente_listbox.configure(yscrollcommand=lb_scroll.set)
    self.os_hist_cliente_listbox.grid(row=0, column=0, sticky="nsew")
    lb_scroll.grid(row=0, column=1, sticky="ns")
    ttk.Button(left_panel, text="Ver todos", command=lambda: _os_hist_clear_cliente_filter(self)).grid(row=2, column=0, sticky="ew", padx=6, pady=(0, 6))
    self.os_hist_cliente_buscar_var.trace_add("write", lambda *_: _os_hist_cliente_listbox_refrescar(self))
    self.os_hist_cliente_listbox.bind("<<ListboxSelect>>", lambda e: _os_hist_cliente_listbox_on_select(self, e))

    right = ttk.Frame(parent)
    right.grid(row=0, column=1, sticky="nsew", padx=(4, 8), pady=8)
    right.columnconfigure(0, weight=1)
    right.rowconfigure(1, weight=1)

    top = ttk.Frame(right)
    top.grid(row=0, column=0, sticky="ew", pady=(0, 8))
    top.columnconfigure(0, weight=1)

    # V118ZX: dos filas de filtros para que el nuevo buscador por cliente no
    # comprima la grilla ni quede cortado en pantallas chicas.
    cliente_row = ttk.Frame(top)
    cliente_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
    cliente_row.columnconfigure(1, weight=1)
    ttk.Label(cliente_row, text="Cliente:").grid(row=0, column=0, sticky="w", padx=(0, 6))
    self.os_hist_cliente_var = tk.StringVar(value="")
    self.os_hist_cliente_values = list(getattr(self, "os_hist_cliente_values", []) or [])
    cliente_combo = ttk.Combobox(
        cliente_row,
        textvariable=self.os_hist_cliente_var,
        values=_os_hist_cliente_combo_values(self, ""),
        width=52,
        state="normal",
    )
    self.os_hist_cliente_combo = cliente_combo
    cliente_combo.grid(row=0, column=1, sticky="ew", padx=(0, 6))
    cliente_combo.bind("<<ComboboxSelected>>", lambda e: _os_hist_refresh(self))
    cliente_combo.bind("<KeyRelease>", lambda e: _os_hist_on_cliente_keyrelease(self, e))
    ttk.Button(cliente_row, text="Limpiar cliente", command=lambda: _os_hist_clear_cliente_filter(self)).grid(row=0, column=2, sticky="e", padx=(0, 6))
    ttk.Label(cliente_row, text="O elegí un cliente de la lista de la izquierda.", foreground="#666666").grid(row=0, column=3, sticky="w")

    filter_row = ttk.Frame(top)
    filter_row.grid(row=1, column=0, sticky="ew")
    ttk.Label(filter_row, text="Estado:").pack(side="left", padx=(0, 4))
    self.os_hist_estado_var = tk.StringVar(value="Todos")
    estado_combo = ttk.Combobox(filter_row, textvariable=self.os_hist_estado_var, values=["Todos"] + OS_ESTADOS, width=20, state="readonly")
    estado_combo.pack(side="left", padx=(0, 10))
    estado_combo.bind("<<ComboboxSelected>>", lambda e: _os_hist_refresh(self))
    self.os_hist_garantia_var = tk.StringVar(value="Todos")  # V119UN2: filtro de garantía retirado de la interfaz.
    ttk.Label(filter_row, text="Facturación:").pack(side="left", padx=(0, 4))
    self.os_hist_facturacion_var = tk.StringVar(value="Todos")
    fact_combo = ttk.Combobox(filter_row, textvariable=self.os_hist_facturacion_var, values=["Todos", "Facturadas", "No facturadas"], width=14, state="readonly")
    fact_combo.pack(side="left", padx=(0, 10))
    fact_combo.bind("<<ComboboxSelected>>", lambda e: _os_hist_refresh(self))
    ttk.Label(filter_row, text="Buscar general:").pack(side="left", padx=(0, 6))
    self.os_hist_buscar_var = tk.StringVar(value="")
    ent = ttk.Entry(filter_row, textvariable=self.os_hist_buscar_var, width=34)
    ent.pack(side="left", padx=4)
    ttk.Button(filter_row, text="Buscar", command=lambda: _os_hist_refresh(self)).pack(side="left", padx=4)
    ttk.Button(
        filter_row,
        text="Mostrar todo",
        command=lambda: (
            self.os_hist_buscar_var.set(""),
            self.os_hist_cliente_var.set(""),
            self.os_hist_estado_var.set("Todos"),
            self.os_hist_facturacion_var.set("Todos"),
            _os_hist_clear_cliente_filter(self),
            _os_hist_refresh(self),
        ),
    ).pack(side="left", padx=4)
    try:
        self.os_hist_buscar_var.trace_add("write", lambda *_: _os_hist_refresh(self))
    except Exception:
        pass

    paned = ttk.PanedWindow(right, orient="vertical")
    paned.grid(row=1, column=0, sticky="nsew")
    grid_frame = ttk.Frame(paned)
    prev_frame = ttk.LabelFrame(paned, text="Vista de la orden seleccionada")
    paned.add(grid_frame, weight=1)
    paned.add(prev_frame, weight=1)

    cols = ("fecha", "numero", "estado", "facturacion", "cliente", "localidad", "tambo", "tecnico", "dispositivo", "adjuntos", "importe", "iva", "total")
    tv = ttk.Treeview(grid_frame, columns=cols, show="headings", height=9, selectmode="extended")
    self.os_hist_tree = tv
    labels = {"fecha": "Fecha", "numero": "N°", "estado": "Estado", "facturacion": "Facturación", "cliente": "Cliente", "localidad": "Localidad", "tambo": "Tambo N°", "tecnico": "Técnico", "dispositivo": "Dispositivo", "adjuntos": "Adj.", "importe": "Importe", "iva": "IVA", "total": "Total"}
    widths = {"fecha": 85, "numero": 95, "estado": 130, "facturacion": 125, "cliente": 240, "localidad": 115, "tambo": 75, "tecnico": 110, "dispositivo": 90, "adjuntos": 50, "importe": 95, "iva": 65, "total": 105}
    for c in cols:
        tv.heading(c, text=labels[c])
        tv.column(c, width=widths[c], anchor="e" if c in ("importe", "iva", "total", "adjuntos") else "w")
    ysb = ttk.Scrollbar(grid_frame, orient="vertical", command=tv.yview)
    xsb = ttk.Scrollbar(grid_frame, orient="horizontal", command=tv.xview)
    tv.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
    # V_FIX_UI_PROFESIONAL: barra de totales al pie de la grilla.
    self.os_hist_totales_var = tk.StringVar(value="")
    ttk.Label(grid_frame, textvariable=self.os_hist_totales_var, foreground="#566573", font=("Segoe UI", 9, "bold"), anchor="e").pack(side="bottom", fill="x", padx=4, pady=(2, 4))
    tv.pack(side="left", fill="both", expand=True)
    ysb.pack(side="right", fill="y")
    xsb.pack(side="bottom", fill="x")
    # V_FIX_COLOR_PAGADOS: mismos colores que en Resúmenes de Cuenta para que
    # se vea de un vistazo qué órdenes ya están cobradas.
    tv.tag_configure("gv_pagado", background="#C6EFCE")
    tv.tag_configure("gv_parcial", background="#FFF3B0")
    # V_FIX_UI_PROFESIONAL: rayado zebra sutil (el color de pago siempre gana).
    tv.tag_configure("gv_zebra", background="#E4E9ED")
    tv.bind("<<TreeviewSelect>>", lambda e: _os_hist_on_select(self, e))
    tv.bind("<Double-1>", lambda e: _os_hist_load_selected_to_form(self))
    tv.bind("<Button-3>", lambda e: _os_hist_show_context_menu(self, e))
    tv.bind("<Control-Button-1>", lambda e: _os_hist_show_context_menu(self, e))

    # V_FIX_UI_PROFESIONAL: vista previa estructurada (antes era un bloque de
    # texto plano). Encabezado + tabla de repuestos + tabla de adjuntos +
    # texto secundario con el resto (mano de obra, stock, cta cte, etc.).
    prev_frame.columnconfigure(0, weight=1)
    prev_frame.rowconfigure(2, weight=1)
    self.os_hist_preview_header_var = tk.StringVar(value="Seleccioná una orden para ver el detalle.")
    ttk.Label(prev_frame, textvariable=self.os_hist_preview_header_var, font=("Segoe UI Semibold", 10)).grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 4))

    tablas_row = ttk.Frame(prev_frame)
    tablas_row.grid(row=1, column=0, sticky="ew", padx=6)
    tablas_row.columnconfigure(0, weight=3)
    tablas_row.columnconfigure(1, weight=2)

    rep_box = ttk.LabelFrame(tablas_row, text="Repuestos")
    rep_box.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
    rep_cols = ("codigo", "descripcion", "cantidad", "precio", "total")
    self.os_hist_repuestos_tv = ttk.Treeview(rep_box, columns=rep_cols, show="headings", height=4)
    rep_labels = {"codigo": "Código", "descripcion": "Descripción", "cantidad": "Cant.", "precio": "Precio", "total": "Total"}
    rep_widths = {"codigo": 80, "descripcion": 220, "cantidad": 55, "precio": 85, "total": 85}
    for c in rep_cols:
        self.os_hist_repuestos_tv.heading(c, text=rep_labels[c])
        self.os_hist_repuestos_tv.column(c, width=rep_widths[c], anchor="e" if c in ("cantidad", "precio", "total") else "w")
    self.os_hist_repuestos_tv.pack(fill="both", expand=True, padx=4, pady=4)

    adj_box = ttk.LabelFrame(tablas_row, text="Adjuntos")
    adj_box.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
    adj_cols = ("nombre", "tamano", "ruta")
    self.os_hist_adjuntos_tv = ttk.Treeview(adj_box, columns=adj_cols, show="headings", height=4)
    adj_labels = {"nombre": "Nombre", "tamano": "Tamaño", "ruta": "Ruta"}
    adj_widths = {"nombre": 140, "tamano": 70, "ruta": 160}
    for c in adj_cols:
        self.os_hist_adjuntos_tv.heading(c, text=adj_labels[c])
        self.os_hist_adjuntos_tv.column(c, width=adj_widths[c], anchor="w")
    self.os_hist_adjuntos_tv.pack(fill="both", expand=True, padx=4, pady=4)

    self.os_hist_preview = tk.Text(prev_frame, height=8, wrap="word", state="disabled")
    self.os_hist_preview.grid(row=2, column=0, sticky="nsew", padx=6, pady=(6, 6))

    hint = ttk.Label(
        right,
        text="Acciones del historial: clic derecho sobre una orden. Doble clic: modificar en formulario.",
        foreground="#666666",
    )
    hint.grid(row=2, column=0, sticky="w", pady=(4, 0))


def _os_crear_subtab_reportes(self, parent) -> None:
    parent.columnconfigure(0, weight=1)
    parent.rowconfigure(2, weight=1)

    top = ttk.LabelFrame(parent, text="Filtros del reporte")
    top.grid(row=0, column=0, sticky="ew", padx=8, pady=8)
    for col in (1, 5):
        try:
            top.columnconfigure(col, weight=1)
        except Exception:
            pass

    self.os_rep_desde_var = tk.StringVar(value="")
    self.os_rep_hasta_var = tk.StringVar(value="")
    self.os_rep_cliente_var = tk.StringVar(value="")
    self.os_rep_estado_var = tk.StringVar(value="Todos")
    self.os_rep_garantia_var = tk.StringVar(value="Todos")
    self.os_rep_facturacion_var = tk.StringVar(value="Todos")

    ttk.Label(top, text="Desde:").grid(row=0, column=0, sticky="w", padx=5, pady=4)
    ttk.Entry(top, textvariable=self.os_rep_desde_var, width=12).grid(row=0, column=1, sticky="w", padx=5, pady=4)
    ttk.Label(top, text="Hasta:").grid(row=0, column=2, sticky="w", padx=5, pady=4)
    ttk.Entry(top, textvariable=self.os_rep_hasta_var, width=12).grid(row=0, column=3, sticky="w", padx=5, pady=4)
    ttk.Label(top, text="Cliente:").grid(row=0, column=4, sticky="w", padx=5, pady=4)
    cliente_combo = ttk.Combobox(top, textvariable=self.os_rep_cliente_var, values=_os_hist_cliente_combo_values(self, ""), width=45, state="normal")
    self.os_rep_cliente_combo = cliente_combo
    cliente_combo.grid(row=0, column=5, sticky="ew", padx=5, pady=4)
    cliente_combo.bind("<KeyRelease>", lambda e: _os_reportes_on_cliente_keyrelease(self, e))
    cliente_combo.bind("<<ComboboxSelected>>", lambda e: _os_reportes_refresh(self))

    ttk.Label(top, text="Estado:").grid(row=1, column=0, sticky="w", padx=5, pady=4)
    estado_combo = ttk.Combobox(top, textvariable=self.os_rep_estado_var, values=["Todos"] + OS_ESTADOS, width=20, state="readonly")
    estado_combo.grid(row=1, column=1, sticky="w", padx=5, pady=4)
    estado_combo.bind("<<ComboboxSelected>>", lambda e: _os_reportes_refresh(self))
    ttk.Label(top, text="Facturación:").grid(row=1, column=2, sticky="w", padx=5, pady=4)
    fact_combo = ttk.Combobox(top, textvariable=self.os_rep_facturacion_var, values=["Todos", "Facturadas", "No facturadas"], width=16, state="readonly")
    fact_combo.grid(row=1, column=3, sticky="w", padx=5, pady=4)
    fact_combo.bind("<<ComboboxSelected>>", lambda e: _os_reportes_refresh(self))

    actions = ttk.Frame(parent)
    actions.grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 6))
    ttk.Button(actions, text="Actualizar reporte", command=lambda: _os_reportes_refresh(self)).pack(side="left", padx=4)
    ttk.Button(actions, text="Limpiar filtros", command=lambda: _os_reportes_clear(self)).pack(side="left", padx=4)
    ttk.Button(actions, text="Generar PDF del reporte", command=lambda: _os_reportes_export_pdf(self, open_pdf=True)).pack(side="left", padx=4)
    ttk.Button(actions, text="Abrir carpeta de reportes", command=lambda: _os_reportes_open_folder(self)).pack(side="left", padx=4)
    ttk.Label(actions, text="Fechas en formato dd/mm/aaaa. El reporte usa los filtros seleccionados.", foreground="#666666").pack(side="left", padx=10)

    paned = ttk.PanedWindow(parent, orient="vertical")
    paned.grid(row=2, column=0, sticky="nsew", padx=8, pady=(0, 8))
    resumen_frame = ttk.LabelFrame(paned, text="Resumen")
    detalle_frame = ttk.LabelFrame(paned, text="Detalle del reporte")
    paned.add(resumen_frame, weight=1)
    paned.add(detalle_frame, weight=2)

    self.os_rep_text = tk.Text(resumen_frame, height=10, wrap="word", state="disabled")
    self.os_rep_text.pack(fill="both", expand=True, padx=6, pady=6)

    cols = ("seccion", "detalle", "cantidad", "importe", "iva", "total")
    tv = ttk.Treeview(detalle_frame, columns=cols, show="headings", height=12)
    self.os_rep_tree = tv
    labels = {"seccion": "Sección", "detalle": "Detalle", "cantidad": "Cant.", "importe": "Importe", "iva": "IVA", "total": "Total / dato"}
    widths = {"seccion": 110, "detalle": 360, "cantidad": 80, "importe": 115, "iva": 105, "total": 125}
    for c in cols:
        tv.heading(c, text=labels[c])
        tv.column(c, width=widths[c], anchor="e" if c in ("cantidad", "importe", "iva", "total") else "w")
    ysb = ttk.Scrollbar(detalle_frame, orient="vertical", command=tv.yview)
    xsb = ttk.Scrollbar(detalle_frame, orient="horizontal", command=tv.xview)
    tv.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
    tv.pack(side="left", fill="both", expand=True)
    ysb.pack(side="right", fill="y")
    xsb.pack(side="bottom", fill="x")

    for var in (self.os_rep_desde_var, self.os_rep_hasta_var):
        try:
            var.trace_add("write", lambda *_: _os_reportes_refresh(self))
        except Exception:
            pass


def _os_crear_subtab_diagnostico(self, parent) -> None:
    parent.columnconfigure(0, weight=1)
    parent.rowconfigure(2, weight=1)

    top = ttk.LabelFrame(parent, text="Cierre técnico / diagnóstico")
    top.grid(row=0, column=0, sticky="ew", padx=8, pady=8)
    top.columnconfigure(0, weight=1)
    ttk.Label(
        top,
        text="Revisa órdenes sin modificar datos: duplicados, totales, stock, PDFs, adjuntos, cuenta corriente y facturación vinculada.",
        foreground="#666666",
    ).grid(row=0, column=0, sticky="w", padx=6, pady=(6, 2))
    self.os_diag_resumen_var = tk.StringVar(value="Diagnóstico no ejecutado")
    ttk.Label(top, textvariable=self.os_diag_resumen_var, font=("TkDefaultFont", 10, "bold")).grid(row=1, column=0, sticky="w", padx=6, pady=(2, 6))

    actions = ttk.Frame(parent)
    actions.grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 6))
    ttk.Button(actions, text="Ejecutar diagnóstico", command=lambda: _os_diag_refresh(self)).pack(side="left", padx=4)
    ttk.Button(actions, text="Guardar diagnóstico TXT", command=lambda: _os_diag_export_txt(self, open_file=True)).pack(side="left", padx=4)
    ttk.Button(actions, text="Abrir carpeta diagnóstico", command=lambda: _os_diag_open_folder(self)).pack(side="left", padx=4)

    paned = ttk.PanedWindow(parent, orient="vertical")
    paned.grid(row=2, column=0, sticky="nsew", padx=8, pady=(0, 8))
    resumen_frame = ttk.LabelFrame(paned, text="Resumen técnico")
    detalle_frame = ttk.LabelFrame(paned, text="Detalle de controles")
    paned.add(resumen_frame, weight=1)
    paned.add(detalle_frame, weight=2)

    self.os_diag_text = tk.Text(resumen_frame, height=10, wrap="word", state="disabled")
    self.os_diag_text.pack(fill="both", expand=True, padx=6, pady=6)

    cols = ("nivel", "area", "orden", "mensaje")
    tv = ttk.Treeview(detalle_frame, columns=cols, show="headings", height=12)
    self.os_diag_tree = tv
    labels = {"nivel": "Nivel", "area": "Área", "orden": "Orden", "mensaje": "Mensaje"}
    widths = {"nivel": 80, "area": 130, "orden": 160, "mensaje": 760}
    for c in cols:
        tv.heading(c, text=labels[c])
        tv.column(c, width=widths[c], anchor="w")
    ysb = ttk.Scrollbar(detalle_frame, orient="vertical", command=tv.yview)
    xsb = ttk.Scrollbar(detalle_frame, orient="horizontal", command=tv.xview)
    tv.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
    tv.pack(side="left", fill="both", expand=True)
    ysb.pack(side="right", fill="y")
    xsb.pack(side="bottom", fill="x")


# ---------------------------------------------------------------------------
# Instalación sobre GestorApp
# ---------------------------------------------------------------------------

def install_ordenes_servicio(app_cls) -> None:
    if getattr(app_cls, "_ordenes_servicio_instalado", False):
        return

    old_crear_tab_facturacion = getattr(app_cls, "_crear_tab_facturacion", None)
    old_fac_build_data = getattr(app_cls, "_fac_build_data", None)
    old_fac_store = getattr(app_cls, "_fac_store", None)
    old_fac_emitir_y_guardar = getattr(app_cls, "_fac_emitir_y_guardar", None)
    old_fac_guardar_pdf_sin_cae = getattr(app_cls, "_fac_guardar_pdf_sin_cae", None)
    old_fac_save_pending_record = getattr(app_cls, "_fac_save_pending_record", None)
    old_refresh_client_combos = getattr(app_cls, "_refresh_client_combos", None)
    old_post_init = getattr(app_cls, "_pro05f_post_init", None)

    def _crear_tab_facturacion_os(self, *args, **kwargs):
        result = old_crear_tab_facturacion(self, *args, **kwargs) if callable(old_crear_tab_facturacion) else None
        try:
            _os_factura_context_install_ui(self)
        except Exception:
            pass
        try:
            # Durante el armado inicial / pre-login no crear ni cargar la pestaña.
            # Se programa para después del login desde _pro05f_post_init_os.
            if _os_debe_diferir_prelogin(self):
                try:
                    self._ordenes_servicio_defer_prelogin = True
                except Exception:
                    pass
                try:
                    enqueue = getattr(self, "_pro15b_enqueue_startup_task", None)
                    if callable(enqueue):
                        enqueue("crear_tab_ordenes_servicio", lambda: _os_programar_creacion_post_login(self), replace=True)
                except Exception:
                    pass
                return result
            _os_crear_tab(self, force=True)
        except Exception as exc:
            try:
                messagebox.showwarning("Órdenes de servicio", f"No se pudo crear la pestaña de Órdenes de servicio.\n\n{exc}")
            except Exception:
                pass
        return result

    def _fac_build_data_os(self, cli, cae, cae_vto, nro, pto_vta):
        data = old_fac_build_data(self, cli, cae, cae_vto, nro, pto_vta) if callable(old_fac_build_data) else {}
        try:
            ctx = _os_factura_context_get(self)
            if _os_factura_context_orders(ctx):
                valid = _os_factura_validate_context(self)
                if isinstance(valid, dict):
                    uids = list(valid.get("uids") or [])
                    numeros = list(valid.get("numeros") or [])
                    item_ids = list(valid.get("ctacte_item_ids") or [])
                    data["origen_orden_servicio_uid"] = ",".join(str(x) for x in uids if str(x).strip())
                    data["origen_orden_servicio_numero"] = ", ".join(str(x) for x in numeros if str(x).strip())
                    data["origen_orden_servicio_item_resumen_id"] = int(item_ids[0]) if len(item_ids) == 1 else 0
                    data["origen_ordenes_servicio_uids"] = uids
                    data["origen_ordenes_servicio_numeros"] = numeros
                    data["origen_ordenes_servicio_item_resumen_ids"] = item_ids
                    data["origen_ordenes_servicio"] = [
                        {
                            "uid": str(r.get("uid") or ""),
                            "numero": str(r.get("numero") or ""),
                            "cliente": str(r.get("cliente") or ""),
                        }
                        for r in list(valid.get("ordenes") or []) if isinstance(r, dict)
                    ]
                    data["omitir_stock_por_orden_servicio"] = True
                    hay_cargos_orden_en_resumen = bool(item_ids)
                    data["omitir_ctacte_por_orden_servicio"] = hay_cargos_orden_en_resumen
                    # En una factura de varias órdenes, sólo se omite stock en los ítems
                    # marcados como originados en orden de servicio. Los ítems manuales
                    # agregados en Facturación conservan el comportamiento normal.
                    data["omitir_stock_por_remito"] = False
                    if hay_cargos_orden_en_resumen:
                        data["impactar_ctacte"] = False
        except Exception:
            raise
        return data

    def _fac_store_os(self, cli, data, pdf_path):
        result = old_fac_store(self, cli, data, pdf_path) if callable(old_fac_store) else {}
        try:
            rec = (result.get("record") or {}) if isinstance(result, dict) else {}
            if _os_factura_uids_from_record(rec):
                mark_res = _os_mark_orders_facturadas_desde_factura(self, rec, pdf_path)
                try:
                    self._os_ultima_vinculacion_factura = mark_res
                except Exception:
                    pass
                try:
                    _os_factura_context_clear(self)
                except Exception:
                    pass
        except Exception as exc:
            try:
                messagebox.showwarning(
                    "Órdenes de servicio",
                    "La factura se guardó, pero no se pudo marcar la(s) orden(es) como facturada(s).\n\n"
                    f"{type(exc).__name__}: {exc}",
                    parent=getattr(self, "fac_tab_emit", None),
                )
            except Exception:
                pass
        return result

    def _fac_emitir_y_guardar_os(self, *args, **kwargs):
        try:
            _os_factura_validate_context(self)
        except Exception as exc:
            messagebox.showwarning("Facturación", str(exc))
            return
        return old_fac_emitir_y_guardar(self, *args, **kwargs) if callable(old_fac_emitir_y_guardar) else None

    def _fac_guardar_pdf_sin_cae_os(self, *args, **kwargs):
        try:
            _os_factura_validate_context(self)
        except Exception as exc:
            messagebox.showwarning("Facturación", str(exc))
            return
        return old_fac_guardar_pdf_sin_cae(self, *args, **kwargs) if callable(old_fac_guardar_pdf_sin_cae) else None

    def _fac_save_pending_record_os(self, cli, *args, **kwargs):
        _os_factura_validate_context(self)
        return old_fac_save_pending_record(self, cli, *args, **kwargs) if callable(old_fac_save_pending_record) else {}

    def _refresh_client_combos_os(self, *args, **kwargs):
        result = old_refresh_client_combos(self, *args, **kwargs) if callable(old_refresh_client_combos) else None
        try:
            if _os_login_ok(self):
                _os_refresh_cliente_values(self)
        except Exception:
            pass
        return result

    def _pro05f_post_init_os(self, *args, **kwargs):
        r = None
        if callable(old_post_init):
            r = old_post_init(self, *args, **kwargs)
        try:
            if _os_login_ok(self):
                _os_programar_creacion_post_login(self, delay=320)
        except Exception:
            pass
        return r

    app_cls._crear_tab_facturacion = _crear_tab_facturacion_os
    if callable(old_fac_build_data):
        app_cls._fac_build_data = _fac_build_data_os
    if callable(old_fac_store):
        app_cls._fac_store = _fac_store_os
    if callable(old_fac_emitir_y_guardar):
        app_cls._fac_emitir_y_guardar = _fac_emitir_y_guardar_os
    if callable(old_fac_guardar_pdf_sin_cae):
        app_cls._fac_guardar_pdf_sin_cae = _fac_guardar_pdf_sin_cae_os
    if callable(old_fac_save_pending_record):
        app_cls._fac_save_pending_record = _fac_save_pending_record_os
    if callable(old_refresh_client_combos):
        app_cls._refresh_client_combos = _refresh_client_combos_os
    if callable(old_post_init):
        app_cls._pro05f_post_init = _pro05f_post_init_os

    app_cls._os_crear_tab = _os_crear_tab
    # V119UM2: exponer constructores de subtabs al GestorApp.
    # El parche V119S del archivo principal envolvía _os_crear_subtab_historial,
    # pero en varias bases el método no estaba publicado en la clase y el wrapper
    # quedaba sin constructor real; por eso el Historial aparecía como pestaña
    # visible pero con el contenido completamente en blanco.
    app_cls._os_crear_subtab_nueva = _os_crear_subtab_nueva
    app_cls._os_crear_subtab_historial = _os_crear_subtab_historial
    app_cls._os_crear_subtab_reportes = _os_crear_subtab_reportes
    app_cls._os_crear_subtab_diagnostico = _os_crear_subtab_diagnostico
    app_cls._os_save_data = _os_save_data
    app_cls._os_hist_refresh = _os_hist_refresh
    app_cls._os_hist_delete_selected = _os_hist_delete_selected
    app_cls._os_adjuntos_open_folder_current = _os_adjuntos_open_folder_current
    app_cls._os_hist_open_adjuntos_folder = _os_hist_open_adjuntos_folder
    app_cls._os_hist_open_factura_pdf = _os_hist_open_factura_pdf
    app_cls._os_hist_preparar_factura = _os_hist_preparar_factura
    app_cls._os_hist_preparar_recibo = _os_hist_preparar_recibo
    app_cls._os_hist_generar_remito_entrega = _os_hist_generar_remito_entrega
    app_cls._os_reportes_refresh = _os_reportes_refresh
    app_cls._os_reportes_export_pdf = _os_reportes_export_pdf
    app_cls._os_current_record_by_uid = _os_current_record_by_uid
    app_cls._os_load_record_into_form = _os_load_record_into_form
    app_cls._os_form_reset = _os_form_reset
    app_cls._os_update_edit_mode = _os_update_edit_mode
    app_cls._os_recalcular_totales = _os_recalcular_totales
    app_cls._ordenes_servicio_instalado = True

