# -*- coding: utf-8 -*-
"""Panel de administración de dispositivos móviles (celulares/tablets).

Muestra los celulares/tablets que alguna vez sincronizaron con este
servidor, permite APROBAR los nuevos (quedan "Pendiente" hasta que alguien
los revisa acá) y BLOQUEAR/DESBLOQUEAR el acceso de cualquiera en cualquier
momento.

Lee y escribe directamente la tabla mobile_devices en PostgreSQL (la misma
base que usa la API móvil / sync_api), sin depender de que esa API esté
corriendo en este momento — solo hace falta que PostgreSQL esté accesible.

Sigue el mismo patrón de extensión que gv_core_mobile_panel.py: es un
módulo aparte que se "engancha" al programa principal con
bind_mobile_devices_methods(GestorApp), sin tocar el archivo principal más
que esas 2 líneas (import + llamada).

Además, permite ASIGNAR NÚMEROS de orden de servicio o remito a un
dispositivo puntual (por ejemplo, antes de que un técnico salga al campo
con pocos números disponibles). Esto sí necesita que la API móvil esté
corriendo, porque reutiliza el mismo generador de numeración a prueba de
choques que usa la API — se envía por HTTP a la propia API, en vez de
tocar los números directamente por SQL. El dispositivo se lleva los
números asignados solo, en su próxima sincronización (que ahora es
automática en la app, no hace falta que el técnico toque nada).

Diseñado para no romper el arranque: si PostgreSQL o la tabla no están
accesibles todavía (por ejemplo, si la API móvil nunca se inició una vez),
el panel muestra el motivo y el resto del programa sigue funcionando.
"""
from __future__ import annotations

import json
import os
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk
from typing import Any

import requests

try:
    from gv_core_logs import log_exception
except Exception:  # pragma: no cover
    def log_exception(*args, **kwargs):
        return None

from gv_data_repositories import _detect_postgres_driver, _quote_ident

try:
    import gv_core_config as _gv_cfg
    _MOBILE_API_CONFIG_DIR = _gv_cfg.BASE_DIR
except Exception:  # pragma: no cover
    _MOBILE_API_CONFIG_DIR = os.path.dirname(os.path.abspath(__file__))

_MOBILE_API_CONFIG_PATH = os.path.join(_MOBILE_API_CONFIG_DIR, "mobile_api_config.json")


_MOBILE_DEVICES_PANEL_VERSION = "V01"


def _mobile_devices_connect(self):
    """Abre una conexión Postgres directa, reusando la configuración que ya
    tiene cargada el programa (mismo host/puerto/usuario que usa para todo
    lo demás)."""
    backend = getattr(self, "data_backend", None)
    if backend is None:
        from gv_data_backend import create_data_backend
        backend = create_data_backend()
        self.data_backend = backend
    cfg = backend.config

    driver = _detect_postgres_driver()
    if not driver:
        raise RuntimeError("No está instalado psycopg ni psycopg2 en este programa")

    kwargs = dict(
        host=cfg.host or "127.0.0.1",
        port=int(cfg.port or 5432),
        dbname=cfg.dbname or "gestion_varitambo",
        user=cfg.user or "postgres",
        password=cfg.password or "",
        sslmode=cfg.sslmode or "prefer",
        connect_timeout=4,
    )
    schema_sql = _quote_ident(cfg.schema or "public")

    if driver == "psycopg":
        import psycopg
        return psycopg.connect(**kwargs), schema_sql
    import psycopg2
    return psycopg2.connect(**kwargs), schema_sql


def _mobile_devices_fetch(self) -> list[dict[str, Any]]:
    conn, schema_sql = _mobile_devices_connect(self)
    try:
        cur = conn.cursor()
        try:
            cur.execute(
                f'''
                SELECT device_id, nombre, tecnico, aprobado, bloqueado,
                       last_seen_at::text AS last_seen_at,
                       creado_at::text AS creado_at,
                       (token != '') AS emparejado
                FROM {schema_sql}.mobile_devices
                ORDER BY last_seen_at DESC
                '''
            )
            columnas = [d[0] for d in cur.description]
            return [dict(zip(columnas, fila)) for fila in cur.fetchall()]
        finally:
            cur.close()
    finally:
        conn.close()


def _mobile_devices_set(
    self,
    device_id: str,
    *,
    aprobado: bool | None = None,
    bloqueado: bool | None = None,
    nombre: str | None = None,
    tecnico: str | None = None,
) -> None:
    conn, schema_sql = _mobile_devices_connect(self)
    try:
        cur = conn.cursor()
        try:
            if aprobado is not None:
                cur.execute(f"UPDATE {schema_sql}.mobile_devices SET aprobado = %s WHERE device_id = %s", (aprobado, device_id))
            if bloqueado is not None:
                cur.execute(f"UPDATE {schema_sql}.mobile_devices SET bloqueado = %s WHERE device_id = %s", (bloqueado, device_id))
            if nombre is not None:
                cur.execute(f"UPDATE {schema_sql}.mobile_devices SET nombre = %s WHERE device_id = %s", (nombre, device_id))
            if tecnico is not None:
                cur.execute(f"UPDATE {schema_sql}.mobile_devices SET tecnico = %s WHERE device_id = %s", (tecnico, device_id))
            conn.commit()
        finally:
            cur.close()
    finally:
        conn.close()


def _mobile_devices_delete(self, device_id: str) -> None:
    """Elimina el dispositivo de la lista. Si ese celular vuelve a
    sincronizar más adelante, el servidor lo va a tratar como nuevo (vuelve
    a aparecer como Pendiente). No borra los números ya reservados/usados
    por ese dispositivo, para no perder el historial de numeración."""
    conn, schema_sql = _mobile_devices_connect(self)
    try:
        cur = conn.cursor()
        try:
            cur.execute(f"DELETE FROM {schema_sql}.mobile_devices WHERE device_id = %s", (device_id,))
            conn.commit()
        finally:
            cur.close()
    finally:
        conn.close()


def _mobile_api_config_load() -> dict[str, str]:
    try:
        with open(_MOBILE_API_CONFIG_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return {
            "api_url": str(data.get("api_url") or "http://127.0.0.1:8787").rstrip("/"),
            "admin_token": str(data.get("admin_token") or ""),
        }
    except Exception:
        return {"api_url": "http://127.0.0.1:8787", "admin_token": ""}


def _mobile_api_config_save(api_url: str, admin_token: str) -> None:
    data = {"api_url": api_url.rstrip("/"), "admin_token": admin_token}
    with open(_MOBILE_API_CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _mobile_api_configurar(self) -> None:
    cfg = _mobile_api_config_load()
    nueva_url = simpledialog.askstring(
        "Configurar API móvil",
        "URL de la API móvil (la misma PC servidor, normalmente):",
        initialvalue=cfg["api_url"],
        parent=self,
    )
    if nueva_url is None:
        return
    nuevo_token = simpledialog.askstring(
        "Configurar API móvil",
        "Token de administrador (VARITAMBO_MOBILE_TOKEN del archivo .env de sync_api):",
        initialvalue=cfg["admin_token"],
        parent=self,
        show="*",
    )
    if nuevo_token is None:
        return
    _mobile_api_config_save(nueva_url.strip(), nuevo_token.strip())
    messagebox.showinfo("Configurar API móvil", "Guardado.")


def _mobile_api_asignar_numeros(self, device_id: str, tipo: str, cantidad: int) -> dict[str, Any]:
    cfg = _mobile_api_config_load()
    if not cfg["admin_token"]:
        raise RuntimeError(
            "Falta configurar el token de administrador. Usá el botón \"Configurar API\" primero "
            "(es el mismo VARITAMBO_MOBILE_TOKEN del archivo .env de sync_api)."
        )
    url = f"{cfg['api_url']}/api/v1/mobile/devices/{device_id}/asignar_numeros"
    resp = requests.post(
        url,
        json={"tipo": tipo, "cantidad": cantidad},
        headers={"x-varitambo-token": cfg["admin_token"]},
        timeout=10,
    )
    if resp.status_code == 401:
        raise RuntimeError("Token de administrador incorrecto. Revisalo con \"Configurar API\".")
    if resp.status_code == 404:
        raise RuntimeError("Ese dispositivo no existe en el servidor.")
    if resp.status_code >= 400:
        raise RuntimeError(f"La API respondió con error {resp.status_code}: {resp.text[:300]}")
    return resp.json()


def _mobile_devices_asignar_dialog(self) -> None:
    tree = getattr(self, "_mobile_devices_tree", None)
    if tree is None:
        return
    seleccion = tree.selection()
    if not seleccion:
        messagebox.showinfo("Asignar números", "Elegí un dispositivo de la lista primero.")
        return
    device_id = seleccion[0]

    win = tk.Toplevel(self)
    win.title("Asignar números")
    win.resizable(False, False)
    win.transient(self)
    win.grab_set()

    ttk.Label(win, text=f"Dispositivo:\n{device_id}", justify="left").pack(padx=16, pady=(14, 8), anchor="w")

    tipo_var = tk.StringVar(value="orden_servicio")
    tipo_frame = ttk.Frame(win)
    tipo_frame.pack(padx=16, pady=(0, 8), anchor="w")
    ttk.Radiobutton(tipo_frame, text="Órdenes de servicio", value="orden_servicio", variable=tipo_var).pack(anchor="w")
    ttk.Radiobutton(tipo_frame, text="Remitos", value="remito", variable=tipo_var).pack(anchor="w")

    cant_frame = ttk.Frame(win)
    cant_frame.pack(padx=16, pady=(0, 8), fill="x")
    ttk.Label(cant_frame, text="Cantidad de números a asignar:").pack(side="left")
    cantidad_var = tk.StringVar(value="10")
    ttk.Spinbox(cant_frame, from_=1, to=500, textvariable=cantidad_var, width=6).pack(side="left", padx=(8, 0))

    status_var = tk.StringVar(value="")
    ttk.Label(win, textvariable=status_var, foreground="#c0392b", wraplength=320, justify="left").pack(
        padx=16, pady=(0, 4), anchor="w"
    )

    def _confirmar() -> None:
        try:
            cantidad = int(cantidad_var.get())
            if cantidad < 1:
                raise ValueError
        except ValueError:
            status_var.set("La cantidad tiene que ser un número mayor a 0.")
            return
        try:
            resultado = _mobile_api_asignar_numeros(self, device_id, tipo_var.get(), cantidad)
        except requests.exceptions.RequestException as exc:
            status_var.set(f"No se pudo conectar con la API móvil (¿está corriendo?). Detalle: {exc}")
            return
        except Exception as exc:
            log_exception("DISPOSITIVOS_MOVIL", "ASIGNAR_NUMEROS", exc)
            status_var.set(str(exc))
            return

        win.destroy()
        cant = resultado.get("cantidad", cantidad)
        messagebox.showinfo(
            "Asignar números",
            f"Se asignaron {cant} número(s) al dispositivo.\n"
            "Se los va a llevar solo en su próxima sincronización (automática).",
        )

    botones = ttk.Frame(win)
    botones.pack(padx=16, pady=(6, 14), fill="x")
    ttk.Button(botones, text="Cancelar", command=win.destroy).pack(side="right", padx=(6, 0))
    ttk.Button(botones, text="Asignar", command=_confirmar).pack(side="right")


def _mobile_devices_fix_treeview_tags() -> None:
    """Arregla un problema conocido de Tkinter en Windows: con el tema
    nativo del sistema, el color de fondo (background) de los tags de un
    Treeview se ignora en las filas normales (solo se respeta al
    seleccionar la fila). Esto filtra esa regla puntual del estilo para que
    los colores por fila sí se vean, sin tocar nada más del estilo general
    del programa. Es seguro llamarla varias veces (no rompe nada si ya
    estaba arreglado)."""
    try:
        style = ttk.Style()

        def _sin_regla_problema(option: str):
            return [
                elemento
                for elemento in style.map("Treeview", query_opt=option)
                if elemento[:2] != ("!disabled", "!selected")
            ]

        style.map("Treeview", background=_sin_regla_problema("background"), foreground=_sin_regla_problema("foreground"))
    except Exception:
        pass


def _crear_tab_dispositivos(self) -> None:
    if getattr(self, "_tab_mobile_devices_created", False):
        return
    nb = getattr(self, "os_nb", None)
    if nb is None:
        try:
            self.after(800, lambda app=self: _crear_tab_dispositivos(app))
        except Exception:
            pass
        return

    frame = ttk.Frame(nb)
    self._tab_mobile_devices = frame
    self._tab_mobile_devices_created = True
    try:
        nb.add(frame, text="Dispositivos móviles")
    except Exception:
        return

    header = ttk.LabelFrame(frame, text="Celulares/tablets que sincronizaron con este servidor")
    header.pack(fill="x", padx=10, pady=8)
    ttk.Label(
        header,
        text=(
            "Cada dispositivo tiene su propio acceso. Los nuevos quedan en \"Pendiente\" hasta que los "
            "apruebes acá. Podés bloquear el acceso a cualquiera en cualquier momento, aunque ya esté aprobado."
        ),
        anchor="w",
        justify="left",
        wraplength=760,
    ).pack(fill="x", padx=8, pady=(6, 6))

    actions = ttk.Frame(frame)
    actions.pack(fill="x", padx=10, pady=(0, 6))
    ttk.Button(actions, text="Refrescar", command=lambda: _mobile_devices_refresh(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Aprobar", command=lambda: _mobile_devices_action(self, "aprobar")).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Reasignar...", command=lambda: _mobile_devices_action(self, "reasignar")).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Bloquear", command=lambda: _mobile_devices_action(self, "bloquear")).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Desbloquear", command=lambda: _mobile_devices_action(self, "desbloquear")).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Eliminar", command=lambda: _mobile_devices_action(self, "eliminar")).pack(side="left", padx=(0, 6))
    ttk.Separator(actions, orient="vertical").pack(side="left", fill="y", padx=6)
    ttk.Button(actions, text="Asignar números...", command=lambda: _mobile_devices_asignar_dialog(self)).pack(side="left", padx=(0, 6))
    ttk.Button(actions, text="Configurar API...", command=lambda: _mobile_api_configurar(self)).pack(side="left", padx=(0, 6))

    self.mobile_devices_status_var = tk.StringVar(value="")
    ttk.Label(frame, textvariable=self.mobile_devices_status_var, anchor="w", foreground="#566573").pack(
        fill="x", padx=10, pady=(0, 4)
    )

    columnas = ("nombre", "tecnico", "device_id", "estado", "emparejado", "ultima_conexion")
    tree = ttk.Treeview(frame, columns=columnas, show="headings", height=14)
    tree.heading("nombre", text="Nombre")
    tree.heading("tecnico", text="Técnico")
    tree.heading("device_id", text="ID de dispositivo")
    tree.heading("estado", text="Estado")
    tree.heading("emparejado", text="Emparejado")
    tree.heading("ultima_conexion", text="Última conexión")
    tree.column("nombre", width=150, anchor="w")
    tree.column("tecnico", width=130, anchor="w")
    tree.column("device_id", width=200, anchor="w")
    tree.column("estado", width=100, anchor="center")
    tree.column("emparejado", width=90, anchor="center")
    tree.column("ultima_conexion", width=140, anchor="center")
    # Colores por estado: verde = aprobado, naranja = pendiente, rojo = bloqueado.
    tree.tag_configure("estado_aprobado", background="#eafaf1", foreground="#1e7e34")
    tree.tag_configure("estado_pendiente", background="#fff8e6", foreground="#b8790a")
    tree.tag_configure("estado_bloqueado", background="#fdecea", foreground="#c0392b")
    tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    self._mobile_devices_tree = tree

    _mobile_devices_fix_treeview_tags()
    _mobile_devices_refresh(self)


def _mobile_devices_refresh(self) -> None:
    tree = getattr(self, "_mobile_devices_tree", None)
    status = getattr(self, "mobile_devices_status_var", None)
    if tree is None:
        return
    _mobile_devices_fix_treeview_tags()
    try:
        filas = _mobile_devices_fetch(self)
    except Exception as exc:
        log_exception("DISPOSITIVOS_MOVIL", "REFRESH", exc)
        if status is not None:
            status.set(
                "No se pudo leer la lista de dispositivos (¿PostgreSQL está accesible? "
                f"¿la API móvil se inició al menos una vez?). Detalle: {exc}"
            )
        return

    for item in tree.get_children():
        tree.delete(item)

    for fila in filas:
        if fila.get("bloqueado"):
            estado = "Bloqueado"
            tag = "estado_bloqueado"
        elif not fila.get("aprobado"):
            estado = "Pendiente"
            tag = "estado_pendiente"
        else:
            estado = "Aprobado"
            tag = "estado_aprobado"
        ultima = str(fila.get("last_seen_at") or "")[:19].replace("T", " ")
        tree.insert(
            "",
            "end",
            iid=str(fila.get("device_id")),
            values=(
                fila.get("nombre") or "(sin nombre)",
                fila.get("tecnico") or "(sin asignar)",
                fila.get("device_id"),
                estado,
                "Sí" if fila.get("emparejado") else "No",
                ultima,
            ),
            tags=(tag,),
        )

    if status is not None:
        if not filas:
            status.set("Todavía no sincronizó ningún dispositivo con este servidor.")
        else:
            pendientes = sum(1 for f in filas if not f.get("aprobado") and not f.get("bloqueado"))
            status.set(f"{len(filas)} dispositivo(s) — {pendientes} pendiente(s) de aprobar.")


def _mobile_devices_aprobar_dialog(self, device_id: str) -> None:
    win = tk.Toplevel(self)
    win.title("Aprobar dispositivo")
    win.resizable(False, False)
    win.transient(self)
    win.grab_set()

    ttk.Label(win, text=f"Dispositivo:\n{device_id}", justify="left").pack(padx=16, pady=(14, 10), anchor="w")

    ttk.Label(win, text="Nombre del dispositivo:").pack(padx=16, anchor="w")
    nombre_var = tk.StringVar(value="")
    ttk.Entry(win, textvariable=nombre_var, width=36).pack(padx=16, pady=(2, 10), anchor="w")

    ttk.Label(win, text="Técnico asignado:").pack(padx=16, anchor="w")
    tecnico_var = tk.StringVar(value="")
    ttk.Entry(win, textvariable=tecnico_var, width=36).pack(padx=16, pady=(2, 4), anchor="w")

    status_var = tk.StringVar(value="")
    ttk.Label(win, textvariable=status_var, foreground="#c0392b", wraplength=320, justify="left").pack(
        padx=16, pady=(4, 4), anchor="w"
    )

    def _confirmar() -> None:
        nombre = nombre_var.get().strip()
        tecnico = tecnico_var.get().strip()
        if not nombre or not tecnico:
            status_var.set("Completá los dos campos: nombre del dispositivo y técnico.")
            return
        try:
            _mobile_devices_set(self, device_id, aprobado=True, nombre=nombre, tecnico=tecnico)
        except Exception as exc:
            log_exception("DISPOSITIVOS_MOVIL", "ACTION_APROBAR", exc)
            status_var.set(f"No se pudo aprobar: {exc}")
            return
        win.destroy()
        _mobile_devices_refresh(self)

    botones = ttk.Frame(win)
    botones.pack(padx=16, pady=(6, 14), fill="x")
    ttk.Button(botones, text="Cancelar", command=win.destroy).pack(side="right", padx=(6, 0))
    ttk.Button(botones, text="Aprobar", command=_confirmar).pack(side="right")


def _mobile_devices_reasignar_dialog(self, device_id: str, *, nombre_actual: str = "", tecnico_actual: str = "") -> None:
    win = tk.Toplevel(self)
    win.title("Reasignar dispositivo")
    win.resizable(False, False)
    win.transient(self)
    win.grab_set()

    ttk.Label(win, text=f"Dispositivo:\n{device_id}", justify="left").pack(padx=16, pady=(14, 10), anchor="w")

    ttk.Label(win, text="Nombre del dispositivo:").pack(padx=16, anchor="w")
    nombre_var = tk.StringVar(value=nombre_actual)
    ttk.Entry(win, textvariable=nombre_var, width=36).pack(padx=16, pady=(2, 10), anchor="w")

    ttk.Label(win, text="Técnico asignado:").pack(padx=16, anchor="w")
    tecnico_var = tk.StringVar(value=tecnico_actual)
    ttk.Entry(win, textvariable=tecnico_var, width=36).pack(padx=16, pady=(2, 4), anchor="w")

    status_var = tk.StringVar(value="")
    ttk.Label(win, textvariable=status_var, foreground="#c0392b", wraplength=320, justify="left").pack(
        padx=16, pady=(4, 4), anchor="w"
    )

    def _confirmar() -> None:
        nombre = nombre_var.get().strip()
        tecnico = tecnico_var.get().strip()
        if not nombre or not tecnico:
            status_var.set("Completá los dos campos: nombre del dispositivo y técnico.")
            return
        try:
            _mobile_devices_set(self, device_id, nombre=nombre, tecnico=tecnico)
        except Exception as exc:
            log_exception("DISPOSITIVOS_MOVIL", "ACTION_REASIGNAR", exc)
            status_var.set(f"No se pudo guardar: {exc}")
            return
        win.destroy()
        _mobile_devices_refresh(self)

    botones = ttk.Frame(win)
    botones.pack(padx=16, pady=(6, 14), fill="x")
    ttk.Button(botones, text="Cancelar", command=win.destroy).pack(side="right", padx=(6, 0))
    ttk.Button(botones, text="Guardar", command=_confirmar).pack(side="right")


def _mobile_devices_action(self, accion: str) -> None:
    tree = getattr(self, "_mobile_devices_tree", None)
    if tree is None:
        return
    seleccion = tree.selection()
    if not seleccion:
        messagebox.showinfo("Dispositivos móviles", "Elegí un dispositivo de la lista primero.")
        return
    device_id = seleccion[0]

    if accion == "aprobar":
        _mobile_devices_aprobar_dialog(self, device_id)
        return

    if accion == "reasignar":
        valores = tree.item(device_id, "values") or ()
        nombre_actual = valores[0] if len(valores) > 0 and valores[0] != "(sin nombre)" else ""
        tecnico_actual = valores[1] if len(valores) > 1 and valores[1] != "(sin asignar)" else ""
        _mobile_devices_reasignar_dialog(self, device_id, nombre_actual=nombre_actual, tecnico_actual=tecnico_actual)
        return

    if accion == "bloquear":
        if not messagebox.askyesno(
            "Bloquear dispositivo",
            f"¿Bloquear el acceso del dispositivo?\n\n{device_id}\n\n"
            "No va a poder sincronizar (subir ni bajar datos) hasta que lo desbloquees.",
        ):
            return

    if accion == "eliminar":
        if not messagebox.askyesno(
            "Eliminar dispositivo",
            f"¿Eliminar este dispositivo de la lista?\n\n{device_id}\n\n"
            "Esto NO se puede deshacer. Si ese celular vuelve a sincronizar más adelante, "
            "va a aparecer de nuevo como dispositivo nuevo (Pendiente de aprobar).",
            icon="warning",
        ):
            return

    try:
        if accion == "bloquear":
            _mobile_devices_set(self, device_id, bloqueado=True)
        elif accion == "desbloquear":
            _mobile_devices_set(self, device_id, bloqueado=False)
        elif accion == "eliminar":
            _mobile_devices_delete(self, device_id)
    except Exception as exc:
        log_exception("DISPOSITIVOS_MOVIL", f"ACTION_{accion.upper()}", exc)
        messagebox.showerror("Dispositivos móviles", f"No se pudo aplicar el cambio: {exc}")
        return

    _mobile_devices_refresh(self)


def bind_mobile_devices_methods(app_cls) -> None:
    if getattr(app_cls, "_mobile_devices_methods_bound_v01", False):
        return

    old_init = getattr(app_cls, "__init__", None)
    if callable(old_init):
        def _init_with_mobile_devices(self, *args, **kwargs):
            old_init(self, *args, **kwargs)
            try:
                _crear_tab_dispositivos(self)
                styler = getattr(self, "_aplicar_estilo_moderno_recursivo", None)
                if callable(styler):
                    try:
                        styler(getattr(self, "_tab_mobile_devices", self))
                    except Exception:
                        pass
            except Exception as exc:
                log_exception("DISPOSITIVOS_MOVIL", "INIT", exc)

        app_cls.__init__ = _init_with_mobile_devices

    app_cls._mobile_devices_methods_bound_v01 = True
