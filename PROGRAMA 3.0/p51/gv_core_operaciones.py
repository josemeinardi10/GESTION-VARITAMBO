# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import sys
import shutil
import zipfile
import tempfile
import calendar
from datetime import datetime, date
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from gv_core_config import (
    BASE_DIR, ARCHIVO_PROVEEDORES, CARPETA_DB_PROVEEDORES, ARCHIVO_DB_PROVEEDORES,
    ARCHIVO_DB_CHEQUES, ARCHIVO_DB_CHEQUES_PROPIOS, CARPETA_PROVEEDORES_DOCS,
    ARCHIVO_CAJA, CARPETA_CAJA, ARCHIVO_CAJA_XLSX,
    ARCHIVO_COMPRAS, CARPETA_COMPRAS, ARCHIVO_DB_COMPRAS,
)
from gv_core_utils import (
    fmt_money_es, hoy_str, parse_fecha_ddmmyyyy, safe_float, solo_digitos,
    set_money_var, sanitize_name, save_json, hoy_ymd, es_forma_cheque, askstring_modal,
)
from gv_core_logs import log_event
from gv_core_services import (
    svc_caja_agregar_manual,
    svc_caja_borrar_mov,
    svc_compra_agregar,
    svc_compra_eliminar,
    svc_compra_generar_pedido_pdf,
    svc_compra_marcar_comprado,
    svc_cheque_aplicar_estado,
    svc_cheque_modificar,
    svc_cheque_borrar,
    svc_proveedor_usar_cheque_pendiente,
    svc_cheque_propio_agregar,
    svc_cheque_propio_aplicar_estado,
    svc_cheque_propio_modificar,
    svc_cheque_propio_borrar,
    resolve_cheque_rownum_by_uid,
    _normalize_cheque_uid,
    compras_reporte_por_proveedor,
    compras_reporte_por_periodo,
    compras_reporte_por_rubro,
    caja_resumen_operativo,
    caja_reporte_por_periodo,
    bancos_formas_disponibles,
    bancos_reporte_movimientos,
    bancos_reporte_por_contraparte,
)


def _prov_key_for_row(self, row: dict | None, ensure: bool = False) -> str:
        fn = getattr(self, '_prov_key_for_record', None)
        if callable(fn):
            try:
                return str(fn(row, ensure=ensure) or '').strip()
            except Exception:
                pass
        return solo_digitos((row or {}).get('cuit', ''))


def _prov_find_selected_record(self):
        key = str(getattr(self, 'prov_sel_norm', '') or '').strip()
        fn = getattr(self, '_prov_find_by_key', None)
        if callable(fn):
            try:
                return fn(key)
            except Exception:
                pass
        if not key:
            return None
        return next((x for x in getattr(self, 'proveedores', []) if solo_digitos(x.get('cuit', '')) == key), None)


def _save_proveedores(self):
        self.proveedores = self._proveedores_ordenados()
        self.provdb["proveedores"] = self.proveedores
        if hasattr(self, '_repo_save_proveedores'):
            self._repo_save_proveedores(self.provdb)
        else:
            save_json(ARCHIVO_PROVEEDORES, self.provdb)
        try:
            self._sync_proveedores_excel()
        except Exception as e:
            messagebox.showwarning("PROOVEDORES.xlsx", f"No se pudo actualizar PROVEEDORES.xlsx\n{e}")


def _sync_proveedores_excel(self):
        os.makedirs(CARPETA_DB_PROVEEDORES, exist_ok=True)
        if not os.path.exists(ARCHIVO_DB_PROVEEDORES):
            wb = Workbook()
            ws = wb.active
            ws.title = "PROVEEDORES"
            ws.append(["NOMBRE","CUIT","TELEFONO","DIRECCION","LOCALIDAD","PROVINCIA","EMAIL","ESTADO"])
            wb.save(ARCHIVO_DB_PROVEEDORES)

        wb = load_workbook(ARCHIVO_DB_PROVEEDORES)
        ws = wb.active
        headers = [str(c.value).strip().upper() if c.value is not None else "" for c in ws[1]]
        required = ["NOMBRE","CUIT","TELEFONO","DIRECCION","LOCALIDAD","PROVINCIA","EMAIL","ESTADO"]
        for col in required:
            if col not in headers:
                headers.append(col)
                ws.cell(row=1, column=len(headers)).value = col
        col_idx = {h:i+1 for i,h in enumerate(headers) if h}

        row_by_cuit = {}
        for r in range(2, ws.max_row+1):
            v = ws.cell(row=r, column=col_idx["CUIT"]).value
            if v is None:
                continue
            key = solo_digitos(str(v))
            if key:
                row_by_cuit[key] = r

        current = set()
        for p in self.proveedores:
            cuit_raw = str(p.get("cuit",""))
            cuit_norm = solo_digitos(cuit_raw)
            if not cuit_norm:
                continue
            current.add(cuit_norm)
            r = row_by_cuit.get(cuit_norm)
            if r is None:
                r = ws.max_row + 1
                row_by_cuit[cuit_norm] = r
                ws.cell(row=r, column=col_idx["CUIT"]).value = cuit_raw

            ws.cell(row=r, column=col_idx["NOMBRE"]).value = p.get("nombre","")
            ws.cell(row=r, column=col_idx["TELEFONO"]).value = p.get("telefono","")
            ws.cell(row=r, column=col_idx["DIRECCION"]).value = p.get("direccion","")
            ws.cell(row=r, column=col_idx["LOCALIDAD"]).value = p.get("localidad","")
            ws.cell(row=r, column=col_idx["PROVINCIA"]).value = p.get("provincia","")
            ws.cell(row=r, column=col_idx["EMAIL"]).value = p.get("email","")
            ws.cell(row=r, column=col_idx["ESTADO"]).value = "ACTIVO"

        for cuit_norm, r in row_by_cuit.items():
            if cuit_norm not in current:
                prev = str(ws.cell(row=r, column=col_idx["ESTADO"]).value or "").strip().upper()
                if prev == "ACTIVO":
                    ws.cell(row=r, column=col_idx["ESTADO"]).value = "ELIMINADO"

        wb.save(ARCHIVO_DB_PROVEEDORES)


def _cheque_set_estado_row(self, rownum: int, estado: str, proveedor: str = "", cuit_prov: str = "", fecha_cedido: str = ""):
        if not os.path.exists(ARCHIVO_DB_CHEQUES):
            raise RuntimeError("No existe CHEQUES.xlsx")
        wb = load_workbook(ARCHIVO_DB_CHEQUES)
        ws = wb.active
        headers = [str(c.value).strip().upper() if c.value is not None else "" for c in ws[1]]

        def ensure_col(name: str) -> int:
            if name not in headers:
                headers.append(name)
                ws.cell(row=1, column=len(headers)).value = name
            return headers.index(name) + 1

        col_estado = ensure_col("ESTADO")
        col_prov = ensure_col("PROVEEDOR")
        col_cuitp = ensure_col("CUIT PROVEEDOR")
        col_fced = ensure_col("FECHA CEDIDO")

        ws.cell(row=rownum, column=col_estado).value = estado
        ws.cell(row=rownum, column=col_prov).value = proveedor
        ws.cell(row=rownum, column=col_cuitp).value = cuit_prov
        # Fecha en que se cedió el cheque (solo si corresponde)
        if (estado or "").strip().upper() == "CEDIDO A":
            ws.cell(row=rownum, column=col_fced).value = fecha_cedido or hoy_str()
        else:
            ws.cell(row=rownum, column=col_fced).value = ""

        est = (estado or "").strip().upper()
        fill = None
        if est == "COBRADO":
            fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        elif est == "PENDIENTE":
            fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        elif est == "RECHAZADO":
            fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        elif est == "CEDIDO A":
            fill = PatternFill(start_color="9DC3E6", end_color="9DC3E6", fill_type="solid")

        if fill is not None:
            for c in range(1, len(headers)+1):
                ws.cell(row=rownum, column=c).fill = fill

        wb.save(ARCHIVO_DB_CHEQUES)


def _cheque_dialog_cedido_a(self, initial_name: str = '', initial_cuit: str = ''):
        dlg = tk.Toplevel(self)
        dlg.title('Ceder cheque')
        dlg.resizable(False, False)
        try:
            dlg.transient(self)
            dlg.grab_set()
        except Exception:
            pass

        proveedores = sorted(list(getattr(self, 'proveedores', []) or []), key=lambda p: str(p.get('nombre', '')).lower())
        provider_map = {}
        values = ['']
        for p in proveedores:
            nombre = str(p.get('nombre', '')).strip()
            cuit = str(p.get('cuit', '')).strip()
            label = f'{nombre} | {cuit}' if cuit else nombre
            provider_map[label] = p
            values.append(label)

        selected = tk.StringVar(value='')
        manual = tk.StringVar(value=str(initial_name or '').strip())
        cuit_var = tk.StringVar(value=solo_digitos(str(initial_cuit or '')))

        initial_label = ''
        init_cuit_norm = solo_digitos(str(initial_cuit or ''))
        init_name_norm = str(initial_name or '').strip().lower()
        for label, prov in provider_map.items():
            prov_cuit = solo_digitos(str(prov.get('cuit', '')))
            prov_name = str(prov.get('nombre', '')).strip().lower()
            if (init_cuit_norm and prov_cuit == init_cuit_norm) or (not init_cuit_norm and init_name_norm and prov_name == init_name_norm):
                initial_label = label
                cuit_var.set(prov_cuit)
                manual.set(str(prov.get('nombre', '')).strip())
                break
        if initial_label:
            selected.set(initial_label)

        def on_select(_evt=None):
            prov = provider_map.get(selected.get())
            if prov:
                manual.set(str(prov.get('nombre', '')).strip())
                cuit_var.set(solo_digitos(str(prov.get('cuit', ''))))
            else:
                cuit_var.set('')

        def on_manual(*_args):
            txt = str(manual.get() or '').strip().lower()
            if not txt:
                selected.set('')
                cuit_var.set('')
                return
            for label, prov in provider_map.items():
                if str(prov.get('nombre', '')).strip().lower() == txt:
                    selected.set(label)
                    cuit_var.set(solo_digitos(str(prov.get('cuit', ''))))
                    return
            selected.set('')
            cuit_var.set('')

        tk.Label(dlg, text='Proveedor cargado').grid(row=0, column=0, sticky='w', padx=8, pady=(10, 4))
        combo = ttk.Combobox(dlg, textvariable=selected, values=values, width=44, state='readonly')
        combo.grid(row=0, column=1, padx=8, pady=(10, 4), sticky='w')
        combo.bind('<<ComboboxSelected>>', on_select)

        tk.Label(dlg, text='O escribir manualmente').grid(row=1, column=0, sticky='w', padx=8, pady=4)
        ent = tk.Entry(dlg, textvariable=manual, width=47)
        ent.grid(row=1, column=1, padx=8, pady=4, sticky='w')
        manual.trace_add('write', on_manual)

        tk.Label(dlg, text='Si elegís un proveedor cargado, el cheque se registrará como pago al proveedor.').grid(row=2, column=0, columnspan=2, sticky='w', padx=8, pady=(2, 8))

        result = {'ok': False, 'cedido_a': '', 'cuit_prov': ''}

        def aceptar():
            cedido_a = str(manual.get() or '').strip()
            if not cedido_a:
                messagebox.showwarning('Cheques', 'Tenés que ingresar a quién fue cedido el cheque.', parent=dlg)
                return
            result['ok'] = True
            result['cedido_a'] = cedido_a
            result['cuit_prov'] = solo_digitos(str(cuit_var.get() or ''))
            dlg.destroy()

        def cancelar():
            dlg.destroy()

        btns = tk.Frame(dlg)
        btns.grid(row=3, column=0, columnspan=2, sticky='e', padx=8, pady=(0, 10))
        tk.Button(btns, text='Aceptar', command=aceptar).pack(side='left', padx=4)
        tk.Button(btns, text='Cancelar', command=cancelar).pack(side='left', padx=4)
        ent.focus_set()
        self.wait_window(dlg)
        return result if result.get('ok') else None


def _crear_tab_proveedores(self):
        frame = tk.Frame(self.notebook)
        self.notebook.add(frame, text="Proveedores")

        self.prov_sel_norm = None
        self.prov_doc_pdf_tmp = ""

        top = tk.Frame(frame)
        top.pack(fill="x", padx=10, pady=6)
        tk.Label(top, text="Buscar").pack(side="left")
        self.prov_buscar_var = tk.StringVar(value="")
        self.prov_buscar_var.trace_add("write", lambda *_: self._prov_refrescar_lista())
        tk.Entry(top, textvariable=self.prov_buscar_var, width=30).pack(side="left", padx=6)
        tk.Button(top, text="Mostrar todos", command=lambda: (self.prov_buscar_var.set(""), self._prov_refrescar_lista())).pack(side="left", padx=6)

        form = tk.LabelFrame(frame, text="Datos del proveedor")
        form.pack(fill="x", padx=10, pady=6)

        self.prov_nombre = tk.StringVar()
        self.prov_cuit = tk.StringVar()
        self.prov_tel = tk.StringVar()
        self.prov_dir = tk.StringVar()
        self.prov_loc = tk.StringVar()
        self.prov_prov = tk.StringVar()
        self.prov_email = tk.StringVar()

        campos = [
            ("Nombre", self.prov_nombre, 32),
            ("CUIT", self.prov_cuit, 18),
            ("Teléfono", self.prov_tel, 18),
            ("Dirección", self.prov_dir, 28),
            ("Localidad", self.prov_loc, 18),
            ("Provincia", self.prov_prov, 18),
            ("Email", self.prov_email, 24),
        ]
        for idx, (lbl, var, w) in enumerate(campos):
            tk.Label(form, text=lbl).grid(row=0, column=idx, sticky="w", padx=4)
            tk.Entry(form, textvariable=var, width=w).grid(row=1, column=idx, padx=4)

        btnf = tk.Frame(frame)
        btnf.pack(fill="x", padx=10, pady=4)
        tk.Button(btnf, text="Agregar", command=self._prov_agregar).pack(side="left", padx=2)
        tk.Button(btnf, text="Modificar", command=self._prov_modificar).pack(side="left", padx=2)
        tk.Button(btnf, text="Eliminar", command=self._prov_eliminar).pack(side="left", padx=2)
        tk.Button(btnf, text="Limpiar formulario", command=self._prov_limpiar_form).pack(side="left", padx=(10,2))

        main = tk.Frame(frame)
        main.pack(fill="both", expand=True, padx=10, pady=10)

        left = tk.Frame(main, width=430)
        left.pack(side="left", fill="both", expand=False, padx=(0,10))
        try:
            left.pack_propagate(False)
        except Exception:
            pass
        prov_tree_wrap = tk.Frame(left)
        prov_tree_wrap.pack(fill="both", expand=True)
        self.prov_tree = ttk.Treeview(prov_tree_wrap, columns=("nombre","cuit"), show="headings", height=18)
        self.prov_tree.heading("nombre", text="PROVEEDOR")
        self.prov_tree.heading("cuit", text="CUIT")
        self.prov_tree.column("nombre", width=260, stretch=True)
        self.prov_tree.column("cuit", width=140, stretch=False)
        prov_vs = ttk.Scrollbar(prov_tree_wrap, orient="vertical", command=self.prov_tree.yview)
        self.prov_tree.configure(yscrollcommand=prov_vs.set)
        self.prov_tree.pack(side="left", fill="both", expand=True)
        prov_vs.pack(side="right", fill="y")
        self.prov_tree.bind("<<TreeviewSelect>>", lambda e: self._prov_on_select())

        right = tk.Frame(main)
        right.pack(side="left", fill="both", expand=True)

        self.prov_saldo_var = tk.StringVar(value="0,00")
        tk.Label(right, text="TOTAL ADEUDADO $:", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        tk.Label(right, textvariable=self.prov_saldo_var, font=("Segoe UI", 14, "bold"), fg="red").pack(anchor="w", pady=(0,8))

        docf = tk.LabelFrame(right, text="Resúmenes / Facturas")
        docf.pack(fill="both", expand=True, pady=6)

        doc_top = tk.Frame(docf)
        doc_top.pack(fill="x", padx=6, pady=4)

        self.prov_doc_tipo = tk.StringVar(value="Factura")
        ttk.Combobox(doc_top, textvariable=self.prov_doc_tipo, values=["Factura","Resumen"], width=10, state="readonly").pack(side="left")

        tk.Label(doc_top, text="Fecha").pack(side="left", padx=(8,2))
        self.prov_doc_fecha = tk.StringVar(value=hoy_str())
        efd = tk.Entry(doc_top, textvariable=self.prov_doc_fecha, width=12)
        efd.pack(side="left")
        efd.bind("<Double-1>", lambda _e: self._open_date_picker(self.prov_doc_fecha))
        tk.Button(doc_top, text="📅", command=lambda: self._open_date_picker(self.prov_doc_fecha)).pack(side="left")

        tk.Label(doc_top, text="N°").pack(side="left", padx=(8,2))
        self.prov_doc_nro = tk.StringVar(value="")
        tk.Entry(doc_top, textvariable=self.prov_doc_nro, width=14).pack(side="left")

        tk.Label(doc_top, text="Monto").pack(side="left", padx=(8,2))
        self.prov_doc_monto = tk.StringVar(value="")
        prov_doc_monto_entry = tk.Entry(doc_top, textvariable=self.prov_doc_monto, width=12)
        prov_doc_monto_entry.pack(side="left")
        prov_doc_monto_entry.bind("<FocusOut>", lambda _e: set_money_var(self.prov_doc_monto))

        tk.Label(doc_top, text="Detalle").pack(side="left", padx=(8,2))
        self.prov_doc_det = tk.StringVar(value="")
        tk.Entry(doc_top, textvariable=self.prov_doc_det, width=36).pack(side="left", padx=2)

        # Botones en línea separada para que el texto se lea completo también en pantallas más angostas
        doc_btns = tk.Frame(docf)
        doc_btns.pack(fill="x", padx=6, pady=(0, 4))
        tk.Button(doc_btns, text="Agregar comprobante", width=20, command=self._prov_doc_agregar).pack(side="left", padx=(0, 6))
        tk.Button(doc_btns, text="Eliminar comprobante", width=20, command=self._prov_doc_eliminar).pack(side="left")

        self.prov_docs_tree = ttk.Treeview(docf, columns=("tipo","fecha","nro","monto","detalle","pdf"), show="headings", height=8)
        cols = [("tipo","TIPO",80),("fecha","FECHA",90),("nro","N°",100),("monto","MONTO",110),("detalle","DETALLE",240),("pdf","PDF",260)]
        for c,t,w in cols:
            self.prov_docs_tree.heading(c, text=t)
            self.prov_docs_tree.column(c, width=w)
        vs1 = ttk.Scrollbar(docf, orient="vertical", command=self.prov_docs_tree.yview)
        self.prov_docs_tree.configure(yscrollcommand=vs1.set)
        self.prov_docs_tree.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        vs1.pack(side="right", fill="y", pady=6)

        payf = tk.LabelFrame(right, text="Pagos a proveedor")
        payf.pack(fill="both", expand=True, pady=6)

        pay_top = tk.Frame(payf)
        pay_top.pack(fill="x", padx=6, pady=4)

        tk.Label(pay_top, text="Fecha").pack(side="left")
        self.prov_pago_fecha = tk.StringVar(value=hoy_str())
        epf = tk.Entry(pay_top, textvariable=self.prov_pago_fecha, width=12)
        epf.pack(side="left", padx=2)
        epf.bind("<Double-1>", lambda _e: self._open_date_picker(self.prov_pago_fecha))
        tk.Button(pay_top, text="📅", command=lambda: self._open_date_picker(self.prov_pago_fecha)).pack(side="left")

        tk.Label(pay_top, text="Forma").pack(side="left", padx=(8,2))
        self.prov_pago_forma = tk.StringVar(value="Transferencia")
        ttk.Combobox(pay_top, textvariable=self.prov_pago_forma, values=["Transferencia","Efectivo","Otro"], width=14, state="readonly").pack(side="left")

        tk.Label(pay_top, text="Monto").pack(side="left", padx=(8,2))
        self.prov_pago_monto = tk.StringVar(value="")
        prov_pago_monto_entry = tk.Entry(pay_top, textvariable=self.prov_pago_monto, width=12)
        prov_pago_monto_entry.pack(side="left")
        prov_pago_monto_entry.bind("<FocusOut>", lambda _e: set_money_var(self.prov_pago_monto))

        tk.Label(pay_top, text="Detalle").pack(side="left", padx=(8,2))
        self.prov_pago_det = tk.StringVar(value="")
        tk.Entry(pay_top, textvariable=self.prov_pago_det, width=36).pack(side="left", padx=2)

        # Botones en línea separada para que no queden cortados en pantallas angostas
        btns = tk.Frame(payf)
        btns.pack(fill="x", padx=6, pady=(0, 4))
        btn_row1 = tk.Frame(btns)
        btn_row1.pack(fill="x", anchor="w")
        btn_row2 = tk.Frame(btns)
        btn_row2.pack(fill="x", anchor="w", pady=(2, 0))
        tk.Button(btn_row1, text="Usar cheque pendiente", command=self._prov_pago_usar_cheque).pack(side="left")
        tk.Button(btn_row2, text="Ingresar pago", command=self._prov_pago_agregar).pack(side="left")
        tk.Button(btn_row2, text="Eliminar pago", command=self._prov_pago_eliminar).pack(side="left", padx=6)

        self.prov_pagos_tree = ttk.Treeview(payf, columns=("fecha","forma","monto","detalle","ref"), show="headings", height=7)
        cols2 = [("fecha","FECHA",90),("forma","FORMA",120),("monto","MONTO",110),("detalle","DETALLE",260),("ref","REF",260)]
        for c,t,w in cols2:
            self.prov_pagos_tree.heading(c, text=t)
            self.prov_pagos_tree.column(c, width=w)
        vs2 = ttk.Scrollbar(payf, orient="vertical", command=self.prov_pagos_tree.yview)
        self.prov_pagos_tree.configure(yscrollcommand=vs2.set)
        self.prov_pagos_tree.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        vs2.pack(side="right", fill="y", pady=6)

        self._prov_refrescar_lista()


def _prov_refrescar_lista(self):
        texto = (self.prov_buscar_var.get() or "").strip().lower()
        try:
            self.prov_tree.delete(*self.prov_tree.get_children())
        except Exception:
            return
        registros = list(getattr(self, "proveedores", []) or [])
        if not registros and isinstance(getattr(self, "provdb", None), dict):
            registros = list(self.provdb.get("proveedores", []) or [])
            try:
                self.proveedores = registros
            except Exception:
                pass
        try:
            registros = self._ordenar_registros_por_nombre(registros)
        except Exception:
            try:
                registros = sorted([r for r in registros if isinstance(r, dict)], key=lambda p: str(p.get("nombre", "")).lower())
            except Exception:
                registros = [r for r in registros if isinstance(r, dict)]
        for p in registros:
            if not isinstance(p, dict):
                continue
            nombre = str(p.get("nombre","") or "")
            cuit = str(p.get("cuit","") or "")
            if texto and (texto not in nombre.lower() and texto not in cuit.lower()):
                continue
            self.prov_tree.insert("", "end", values=(nombre, cuit))


def _prov_on_select(self):
        sel = self.prov_tree.selection()
        if not sel:
            return
        vals = self.prov_tree.item(sel[0], "values")
        if not vals:
            return
        key = str(sel[0] or '').strip()
        self.prov_sel_norm = key or solo_digitos(str(vals[1]))
        p = _prov_find_selected_record(self)
        if not p:
            return
        self.prov_nombre.set(p.get("nombre",""))
        self.prov_cuit.set(p.get("cuit",""))
        self.prov_tel.set(p.get("telefono",""))
        self.prov_dir.set(p.get("direccion",""))
        self.prov_loc.set(p.get("localidad",""))
        self.prov_prov.set(p.get("provincia",""))
        self.prov_email.set(p.get("email",""))
        self._prov_refrescar_detalle()


def _prov_det_obj(self) -> dict:
        if not self.prov_sel_norm:
            return {"docs": [], "pagos": []}
        self.provdb.setdefault("data", {})
        self.provdb["data"].setdefault(self.prov_sel_norm, {"docs": [], "pagos": []})
        return self.provdb["data"][self.prov_sel_norm]


def _prov_calcular_saldo(self) -> float:
        obj = self._prov_det_obj()
        deuda = sum(float(d.get("monto", 0.0)) for d in obj.get("docs", []))
        pagos = sum(float(p.get("monto", 0.0)) for p in obj.get("pagos", []))
        return deuda - pagos


def _prov_refrescar_detalle(self):
        obj = self._prov_det_obj()
        self.prov_docs_tree.delete(*self.prov_docs_tree.get_children())
        for d in obj.get("docs", []):
            did = str(d.get("id", ""))
            monto = float(d.get("monto", 0.0))
            self.prov_docs_tree.insert("", "end", iid=did, values=(d.get("tipo",""), d.get("fecha",""), d.get("nro",""), fmt_money_es(monto), d.get("detalle",""), d.get("pdf_path","")))
        self.prov_pagos_tree.delete(*self.prov_pagos_tree.get_children())
        for p in obj.get("pagos", []):
            pid = str(p.get("id", ""))
            monto = float(p.get("monto", 0.0))
            self.prov_pagos_tree.insert("", "end", iid=pid, values=(p.get("fecha",""), p.get("forma",""), fmt_money_es(monto), p.get("detalle",""), p.get("ref","")))
        self.prov_saldo_var.set(fmt_money_es(self._prov_calcular_saldo()))


def _prov__parse_cheque_tercero_pago(pago: dict | None) -> dict:
        pago = dict(pago or {})
        ref = str(pago.get("ref", "") or "").strip()
        forma = str(pago.get("forma", "") or "").strip().lower()
        detalle = str(pago.get("detalle", "") or "").strip().lower()
        if not (
            ref.upper().startswith("CHT:")
            or "cheque tercero" in forma
            or "cheque tercero" in detalle
            or "cheque terceros" in forma
            or "cheque terceros" in detalle
        ):
            return {}
        parts = ref.split(":")
        num = ""
        banco = ""
        if len(parts) >= 2:
            num = solo_digitos(parts[1]) or str(parts[1]).strip()
        if len(parts) >= 3:
            banco = str(parts[2]).strip()
        if not num:
            num = solo_digitos(pago.get("cheque_numero", "")) or str(pago.get("cheque_numero", "") or "").strip()
        if not banco:
            banco = str(pago.get("cheque_banco", "") or "").strip()
        try:
            monto = float(pago.get("monto", 0.0) or 0.0)
        except Exception:
            monto = 0.0
        try:
            rownum = int(pago.get("cheque_rownum", 0) or 0)
        except Exception:
            rownum = 0
        return {
            'uid': _normalize_cheque_uid(pago.get('cheque_uid', '')),
            "num": str(num or "").strip(),
            "banco": str(banco or "").strip(),
            "monto": float(monto),
            "ref": ref,
            "rownum": int(rownum or 0),
            "fecha": str(pago.get("fecha", "") or "").strip(),
            "fecha_cedido": str(pago.get("cheque_fecha_cedido", "") or "").strip(),
            "prov_nombre": str(pago.get("cheque_proveedor", "") or "").strip(),
            "prov_cuit": solo_digitos(pago.get("cheque_cuit_proveedor", "")),
        }


def _prov__find_cheque_tercero_row_for_pago(self, pago: dict | None, proveedor: dict | None = None) -> int:
        info = _prov__parse_cheque_tercero_pago(pago)
        if not info:
            return 0
        proveedor = dict(proveedor or {})

        def _norm_text(value: str) -> str:
            txt = str(value or "").strip().lower()
            return " ".join(txt.split())

        def _same_or_contains(a: str, b: str) -> bool:
            a = _norm_text(a)
            b = _norm_text(b)
            if not a or not b:
                return False
            return a == b or a in b or b in a

        prov_nombre = _norm_text((proveedor or {}).get("nombre", "")) or _norm_text(info.get("prov_nombre", ""))
        prov_cuit = solo_digitos((proveedor or {}).get("cuit", "")) or solo_digitos(info.get("prov_cuit", ""))
        num_target = solo_digitos(info.get("num", "")) or str(info.get("num", "") or "").strip()
        banco_target = _norm_text(info.get("banco", ""))
        monto_target = float(info.get("monto", 0.0) or 0.0)
        fecha_target = str(info.get("fecha_cedido", "") or info.get("fecha", "") or "").strip()
        row_target = int(info.get("rownum", 0) or 0)
        uid_target = _normalize_cheque_uid(info.get('uid', ''))

        try:
            rows = list(self._load_cheques_rows())
        except Exception:
            rows = []
        if not rows and not os.path.exists(ARCHIVO_DB_CHEQUES):
            return 0

        if uid_target:
            for row in rows:
                if _normalize_cheque_uid(row.get('CHEQUE_UID', '') or row.get('cheque_uid', '')) == uid_target:
                    return int(row.get('_ROW', 0) or 0)

        for row in rows:
            est = str(row.get("ESTADO", "") or "").strip().upper()
            if est != "CEDIDO A":
                continue
            rownum = int(row.get("_ROW", 0) or 0)
            row_num = solo_digitos(row.get("NUMERO CHEQUE", "")) or str(row.get("NUMERO CHEQUE", "") or "").strip()
            if row_target and rownum == row_target:
                if num_target and str(row_num) != str(num_target):
                    continue
                return rownum

        candidatos: list[dict] = []
        for row in rows:
            est = str(row.get("ESTADO", "") or "").strip().upper()
            if est != "CEDIDO A":
                continue
            row_num = solo_digitos(row.get("NUMERO CHEQUE", "")) or str(row.get("NUMERO CHEQUE", "") or "").strip()
            if num_target and str(row_num or "").strip() != str(num_target or "").strip():
                continue
            try:
                row_monto = float(str(row.get("MONTO", 0.0) or 0.0).replace(",", "."))
            except Exception:
                row_monto = 0.0
            candidatos.append({
                "rownum": int(row.get("_ROW", 0) or 0),
                "banco": _norm_text(row.get("BANCO", "")),
                "monto": float(row_monto),
                "prov_nombre": _norm_text(row.get("PROVEEDOR", "") or row.get("CEDIDO A", "")),
                "prov_cuit": solo_digitos(row.get("CUIT PROVEEDOR", "")),
                "fecha_cedido": str(row.get("FECHA CEDIDO", "") or "").strip(),
            })

        if not candidatos:
            return 0

        scored: list[tuple[int, int]] = []
        for it in candidatos:
            score = 0
            if banco_target and it.get("banco", "") == banco_target:
                score += 2
            if monto_target > 0 and abs(float(it.get("monto", 0.0)) - float(monto_target)) <= 0.05:
                score += 3
            if prov_cuit and str(it.get("prov_cuit", "") or "") == prov_cuit:
                score += 6
            if prov_nombre and _same_or_contains(it.get("prov_nombre", ""), prov_nombre):
                score += 5
            if fecha_target and str(it.get("fecha_cedido", "") or "").strip() == fecha_target:
                score += 2
            if row_target and int(it.get("rownum", 0) or 0) == row_target:
                score += 20
            scored.append((score, int(it.get("rownum", 0) or 0)))

        scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
        if not scored:
            return 0
        top_score = int(scored[0][0] or 0)
        top_items = [it for it in scored if int(it[0] or 0) == top_score]
        top_items.sort(key=lambda x: int(x[1] or 0), reverse=True)
        return int(top_items[0][1] or 0)

def _prov_limpiar_form(self):
        self.prov_sel_norm = None
        self.prov_nombre.set("")
        self.prov_cuit.set("")
        self.prov_tel.set("")
        self.prov_dir.set("")
        self.prov_loc.set("")
        self.prov_prov.set("")
        self.prov_email.set("")
        self.prov_doc_pdf_tmp = ""
        try:
            self.prov_tree.selection_remove(self.prov_tree.selection())
        except Exception:
            pass


def _prov_agregar(self):
        nombre = self.prov_nombre.get().strip()
        cuit = self.prov_cuit.get().strip()
        if not nombre or not cuit:
            messagebox.showwarning("Proveedores", "Nombre y CUIT son obligatorios.")
            return
        cuit_norm = solo_digitos(cuit)
        if any(solo_digitos(p.get("cuit","")) == cuit_norm for p in self.proveedores):
            messagebox.showwarning("Proveedores", "Ese proveedor ya existe.")
            return
        self.proveedores.append({
            "nombre": nombre,
            "cuit": cuit,
            "telefono": self.prov_tel.get().strip(),
            "direccion": self.prov_dir.get().strip(),
            "localidad": self.prov_loc.get().strip(),
            "provincia": self.prov_prov.get().strip(),
            "email": self.prov_email.get().strip(),
        })
        self._save_proveedores()
        try:
            self._cp_refrescar_proveedores_combo()
        except Exception:
            pass

        self._prov_refrescar_lista()


def _prov_modificar(self):
        if not self.prov_sel_norm:
            messagebox.showinfo("Proveedores", "Seleccioná un proveedor.")
            return
        p = _prov_find_selected_record(self)
        if not p:
            return
        p.update({
            "nombre": self.prov_nombre.get().strip(),
            "telefono": self.prov_tel.get().strip(),
            "direccion": self.prov_dir.get().strip(),
            "localidad": self.prov_loc.get().strip(),
            "provincia": self.prov_prov.get().strip(),
            "email": self.prov_email.get().strip(),
        })
        self._save_proveedores()
        try:
            self._cp_refrescar_proveedores_combo()
        except Exception:
            pass

        self._prov_refrescar_lista()


def _prov_eliminar(self):
        if not self.prov_sel_norm:
            messagebox.showinfo("Proveedores", "Seleccioná un proveedor.")
            return
        if not messagebox.askyesno("Proveedores", "¿Eliminar este proveedor?"):
            return
        self.proveedores = [x for x in self.proveedores if _prov_key_for_row(self, x, ensure=False) != self.prov_sel_norm]
        try:
            self.provdb.get("data", {}).pop(self.prov_sel_norm, None)
        except Exception:
            pass
        self.prov_sel_norm = None
        self._save_proveedores()
        try:
            self._cp_refrescar_proveedores_combo()
        except Exception:
            pass

        self._prov_refrescar_lista()
        self.prov_docs_tree.delete(*self.prov_docs_tree.get_children())
        self.prov_pagos_tree.delete(*self.prov_pagos_tree.get_children())
        self.prov_saldo_var.set("0,00")


def _prov_doc_adjuntar_pdf(self):
        ruta = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if ruta:
            self.prov_doc_pdf_tmp = ruta
            messagebox.showinfo("PDF", "PDF seleccionado. Al agregar se copiará a la carpeta del proveedor.")


def _prov_doc_agregar(self):
        if not self.prov_sel_norm:
            messagebox.showwarning("Proveedores", "Seleccioná un proveedor.")
            return
        monto = safe_float(self.prov_doc_monto.get())
        if monto <= 0:
            messagebox.showwarning("Proveedores", "El monto debe ser mayor a 0.")
            return
        fecha = self.prov_doc_fecha.get().strip()
        if not parse_fecha_ddmmyyyy(fecha):
            messagebox.showwarning("Proveedores", "Fecha inválida.")
            return
        tipo = self.prov_doc_tipo.get()
        nro = self.prov_doc_nro.get().strip()
        det = self.prov_doc_det.get().strip()

        pdf_path = ""
        if self.prov_doc_pdf_tmp:
            prov = _prov_find_selected_record(self)
            base = sanitize_name((prov or {}).get("nombre","Proveedor")) + "_" + self.prov_sel_norm
            sub = "FACTURAS" if tipo == "Factura" else "RESUMENES"
            carpeta = os.path.join(CARPETA_PROVEEDORES_DOCS, base, sub)
            os.makedirs(carpeta, exist_ok=True)
            dst = os.path.join(carpeta, os.path.basename(self.prov_doc_pdf_tmp))
            try:
                import shutil
                shutil.copy2(self.prov_doc_pdf_tmp, dst)
                pdf_path = dst
            except Exception:
                pdf_path = self.prov_doc_pdf_tmp
            self.prov_doc_pdf_tmp = ""

        obj = self._prov_det_obj()
        nid = int(self.provdb["_meta"].get("next_doc", 1))
        self.provdb["_meta"]["next_doc"] = nid + 1
        obj.setdefault("docs", []).append({"id": nid, "tipo": tipo, "fecha": fecha, "nro": nro, "monto": float(monto), "detalle": det, "pdf_path": pdf_path})
        self._save_proveedores()
        self._prov_refrescar_detalle()


def _prov_doc_eliminar(self):
        if not self.prov_sel_norm:
            return
        sel = self.prov_docs_tree.selection()
        if not sel:
            return
        did = int(sel[0])
        obj = self._prov_det_obj()
        obj["docs"] = [d for d in obj.get("docs", []) if int(d.get("id", 0)) != did]
        self._save_proveedores()
        self._prov_refrescar_detalle()


def _prov_pago_agregar(self):
        if not self.prov_sel_norm:
            messagebox.showwarning("Proveedores", "Seleccioná un proveedor.")
            return
        monto = safe_float(self.prov_pago_monto.get())
        if monto <= 0:
            messagebox.showwarning("Proveedores", "El monto debe ser mayor a 0.")
            return
        fecha = self.prov_pago_fecha.get().strip()
        if not parse_fecha_ddmmyyyy(fecha):
            messagebox.showwarning("Proveedores", "Fecha inválida.")
            return
        forma = self.prov_pago_forma.get()
        # Cheques: se manejan por separado
        if es_forma_cheque(forma):
            messagebox.showinfo(
                "Proveedores",
                "Para pagar con cheque pendiente usá el botón 'Usar cheque pendiente'.\n"
                "Para cheques propios cargalos en la planilla / pestaña de Cheques propios (se aplica automáticamente al proveedor)."
            )
            return
        det = self.prov_pago_det.get().strip()
        prov = _prov_find_selected_record(self) or {}
        obj = self._prov_det_obj()
        nid = int(self.provdb["_meta"].get("next_pago", 1))
        self.provdb["_meta"]["next_pago"] = nid + 1
        pago = {"id": nid, "fecha": fecha, "forma": forma, "monto": float(monto), "detalle": det, "ref": ""}
        obj.setdefault("pagos", []).append(pago)
        self._save_proveedores()
        # Caja: si el pago fue en efectivo, restar de caja
        try:
            if (forma or '').strip().lower() == 'efectivo':
                ref = f"CAJA_PROV_EFECTIVO:{self.prov_sel_norm}:{nid}"
                pago["ref"] = ref
                caja_id = self._caja_add_mov(
                    descripcion=f"PAGO A {prov.get('nombre', '')}",
                    debe=0.0,
                    haber=float(monto),
                    fecha=fecha,
                    ref=ref,
                )
                pago["caja_id"] = caja_id
                pago["caja_ref"] = ref
                self._save_proveedores()
        except Exception as _e_caja_prov:
            # PRO_16 FIX: si falla el alta en caja, el pago quedaba
            # registrado en Proveedores pero caja nunca se enteraba,
            # desincronizando los dos en silencio. Se deja registro.
            try:
                log_event('CAJA', 'No se pudo dar de alta en caja el pago a proveedor', detalle=f'{type(_e_caja_prov).__name__}: {_e_caja_prov}', level='WARNING')
            except Exception:
                pass
        self._prov_refrescar_detalle()


def _prov_pago_eliminar(self):
        if not self.prov_sel_norm:
            return
        sel = self.prov_pagos_tree.selection()
        if not sel:
            return
        pid = int(sel[0])
        obj = self._prov_det_obj()
        pago = next((p for p in obj.get("pagos", []) if int(p.get("id", 0)) == pid), None)
        if pago is None:
            return

        prov = _prov_find_selected_record(self) or {}
        cheque_info = _prov__parse_cheque_tercero_pago(pago)
        if cheque_info:
            cheque_rownum = _prov__find_cheque_tercero_row_for_pago(self, pago, prov)
            if not cheque_rownum:
                messagebox.showerror(
                    "Proveedores",
                    "No se pudo ubicar el cheque asociado a este pago.\n\n"
                    "No se eliminó el pago para evitar desacompasar Proveedores y Cheques."
                )
                return
            try:
                svc_cheque_aplicar_estado(
                    self,
                    rownum=int(cheque_rownum),
                    estado='PENDIENTE',
                    cedido_a='',
                    fecha_cedido='',
                    cuit_prov='',
                )
            except Exception as exc:
                messagebox.showerror(
                    "Proveedores",
                    f"No se pudo liberar el cheque asociado antes de eliminar el pago:\n{exc}"
                )
                return
            obj = self._prov_det_obj()
            pago = next((p for p in obj.get("pagos", []) if int(p.get("id", 0)) == pid), None)
            if pago is None:
                try:
                    self._prov_refrescar_detalle()
                except Exception:
                    pass
                try:
                    self._cheques_refrescar()
                except Exception:
                    pass
                return

        obj["pagos"] = [p for p in obj.get("pagos", []) if int(p.get("id", 0)) != pid]
        self._save_proveedores()
        try:
            if pago and (str(pago.get("forma", "")).strip().lower() == "efectivo"):
                if pago.get("caja_id") is not None:
                    self._caja_remove_mov(int(pago.get("caja_id")))
                else:
                    self._caja_remove_mov(ref=str(pago.get("caja_ref", "")))
        except Exception as _e_caja_prov_del:
            # PRO_16 FIX: mismo caso que al dar de alta - si no se puede
            # borrar el movimiento de caja del pago eliminado, quedaba en
            # silencio y caja se desincronizaba de Proveedores. Se registra.
            try:
                log_event('CAJA', 'No se pudo eliminar de caja el pago a proveedor borrado', detalle=f'{type(_e_caja_prov_del).__name__}: {_e_caja_prov_del}', level='WARNING')
            except Exception:
                pass
        self._prov_refrescar_detalle()
        if cheque_info:
            try:
                self._cheques_refrescar()
            except Exception:
                pass


def _prov_pago_usar_cheque(self):
        if not self.prov_sel_norm:
            messagebox.showwarning("Proveedores", "Seleccioná un proveedor.")
            return
        rows = self._load_cheques_rows()
        pend = [r for r in rows if str(r.get("ESTADO","")).strip().upper() == "PENDIENTE"]
        if not pend:
            messagebox.showinfo("Cheques", "No hay cheques pendientes.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Seleccionar cheque pendiente")
        dlg.geometry("900x420")
        tree = ttk.Treeview(dlg, columns=("fent","tipo","num","banco","fvto","monto","cliente"), show="headings")
        coldef = [("fent","ENTREGADO",110),("tipo","TIPO",80),("num","N°",110),("banco","BANCO",170),("fvto","VTO",110),("monto","MONTO",110),("cliente","CLIENTE",220)]
        for c,t,w in coldef:
            tree.heading(c, text=t)
            tree.column(c, width=w)
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        for r in pend:
            iid = _normalize_cheque_uid(r.get('CHEQUE_UID', '') or r.get('cheque_uid', '')) or str(r.get("_ROW",""))
            tree.insert("", "end", iid=iid, values=(r.get("FECHA ENTREGADO",""), r.get("TIPO","CHEQUE"), r.get("NUMERO CHEQUE",""), r.get("BANCO",""), r.get("FECHA VENCIMIENTO",""), fmt_money_es(safe_float(r.get("MONTO",0.0))), r.get("CLIENTE","")))

        def usar():
            sel = tree.selection()
            if not sel:
                return
            iid_sel = str(sel[0] or '').strip()
            cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHT-') else ''
            rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
            prov = _prov_find_selected_record(self)
            prov_nombre = (prov or {}).get("nombre", "")
            try:
                svc_proveedor_usar_cheque_pendiente(
                    self,
                    prov_norm=str(getattr(self, 'prov_sel_norm', '') or ''),
                    prov_nombre=prov_nombre,
                    rownum=rownum,
                    cheque_uid=cheque_uid,
                    fecha=self.prov_pago_fecha.get().strip() or hoy_str(),
                )
            except Exception as exc:
                messagebox.showerror("Cheques", f"No se pudo usar el cheque pendiente:\n{exc}")
                return
            try:
                self._prov_refrescar_detalle()
            except Exception:
                pass
            try:
                self._cheques_refrescar()
            except Exception:
                pass
            try:
                self.after(350, lambda: self._cheques_refrescar())
            except Exception:
                pass
            dlg.destroy()

        tk.Button(dlg, text="Usar cheque seleccionado", command=usar).pack(pady=6)


def _prov_pago_usar_cheque_propio(self):
        if not self.prov_sel_norm:
            messagebox.showwarning("Proveedores", "Seleccioná un proveedor.")
            return
        rows = self._load_cheques_propios_rows()
        disp = [
            r for r in rows
            if str(r.get("ESTADO","")).strip().upper() not in ("ANULADO", "USADO", "PAGADO", "RECHAZADO")
        ]
        disp = self._cp_sort_rows(disp)
        if not disp:
            messagebox.showinfo("Cheques propios", "No hay cheques propios disponibles.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Seleccionar cheque propio")
        dlg.geometry("900x380")

        tree = ttk.Treeview(dlg, columns=("tipo","fdado","fvto","num","monto","dest","estado"), show="headings")
        for col,title,w in [("tipo","TIPO",70),("fdado","FECHA DADO",110),("fvto","FECHA VTO",110),("num","NUMERO",120),("monto","MONTO",100),("dest","DESTINATARIO",260),("estado","ESTADO",100)]:
            tree.heading(col, text=title)
            tree.column(col, width=w)
        vs = ttk.Scrollbar(dlg, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vs.set)
        tree.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        vs.pack(side="right", fill="y")

        for r in disp:
            iid = _normalize_cheque_uid(r.get('CHEQUE_UID', '') or r.get('cheque_uid', '')) or str(r.get("_ROW",""))
            tree.insert("", "end", iid=iid, values=(
                r.get("TIPO",""), r.get("FECHA DADO",""), r.get("FECHA VTO",""), r.get("NUMERO",""),
                fmt_money_es(safe_float(r.get("MONTO", 0.0))), r.get("DESTINATARIO",""), r.get("ESTADO",""),
            ))

        def usar():
            sel = tree.selection()
            if not sel:
                return
            iid_sel = str(sel[0] or '').strip()
            cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHP-') else ''
            rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
            if rownum <= 0:
                messagebox.showwarning('Cheques propios', 'No se pudo identificar el cheque.')
                return
            r = next((x for x in disp if int(x.get("_ROW",0)) == rownum), None)
            if not r:
                return
            monto = safe_float(str(r.get("MONTO","0")))
            if monto <= 0:
                return

            obj = self._prov_det_obj()
            nid = int(self.provdb["_meta"].get("next_pago", 1))
            self.provdb["_meta"]["next_pago"] = nid + 1
            ref = "Cheque propio {} ({})".format(r.get("NUMERO",""), r.get("TIPO","Cheque"))
            obj.setdefault("pagos", []).append({"id": nid, "fecha": hoy_str(), "forma": "Cheque propio", "monto": float(monto), "detalle": "Cheque propio", "ref": ref})

            prov = _prov_find_selected_record(self)
            prov_nombre = (prov or {}).get("nombre","")
            prov_cuit = (prov or {}).get("cuit","")
            try:
                svc_cheque_propio_modificar(self, rownum=rownum, cheque_uid=cheque_uid, updates={
                    "TIPO": r.get("TIPO","Cheque"),
                    "FECHA DADO": r.get("FECHA DADO",""),
                    "FECHA VTO": r.get("FECHA VTO",""),
                    "NUMERO": r.get("NUMERO",""),
                    "MONTO": safe_float(r.get("MONTO", 0.0)),
                    "DESTINATARIO": prov_nombre,
                    "DESTINATARIO_TIPO": "PROVEEDOR",
                    "CUIT PROV": prov_cuit,
                    "ESTADO": "USADO",
                })
            except Exception as exc:
                messagebox.showerror("Cheques propios", f"No se pudo usar el cheque propio:\n{exc}")
                return

            self._save_proveedores()
            self._prov_refrescar_detalle()
            if hasattr(self, "cp_tree"):
                self._cp_refrescar()
            dlg.destroy()

        tk.Button(dlg, text="Usar como pago", command=usar).pack(pady=(0,10))


def _exportar_datos(self):
        """Crea un archivo ZIP con todos los datos del programa."""
        nombre = f"BACKUP_GESTOR_{datetime.now().strftime('%Y%m%d_%H%M')}.zip"
        ruta = filedialog.asksaveasfilename(
            title="Exportar datos",
            defaultextension=".zip",
            initialfile=nombre,
            filetypes=[("Backup ZIP", "*.zip")],
        )
        if not ruta:
            return
        try:
            paths = self._backup_include_paths()
            with zipfile.ZipFile(ruta, "w", compression=zipfile.ZIP_DEFLATED) as z:
                for p in paths:
                    if os.path.isdir(p):
                        for root, dirs, files in os.walk(p):
                            # excluir venv y __pycache__
                            dirs[:] = [d for d in dirs if d.lower() not in ("venv", ".venv", "__pycache__", "afip_cache")]
                            for f in files:
                                if f.endswith(".py") or f.endswith(".bat"):
                                    continue
                                full = os.path.join(root, f)
                                arc = os.path.relpath(full, BASE_DIR)
                                z.write(full, arc)
                    else:
                        if p.endswith(".py") or p.endswith(".bat"):
                            continue
                        arc = os.path.relpath(p, BASE_DIR)
                        z.write(p, arc)
            messagebox.showinfo("Exportar datos", "Backup creado correctamente:\n\n" + ruta)
        except Exception as e:
            messagebox.showerror("Exportar datos", f"No se pudo exportar:\n\n{e}")


def _importar_datos(self):
        """Importa un ZIP de backup y restaura los datos en la carpeta del programa."""
        ruta = filedialog.askopenfilename(
            title="Importar datos",
            filetypes=[("Backup ZIP", "*.zip")],
        )
        if not ruta:
            return
        if not messagebox.askyesno(
            "Importar datos",
            "Esto va a sobrescribir los datos actuales (Excels, PDFs y JSON).\n\n¿Continuar?",
        ):
            return
        try:
            # extraer a temp y luego copiar encima (para evitar backup parcial)
            tmp = tempfile.mkdtemp(prefix="IMPORT_GESTOR_")
            with zipfile.ZipFile(ruta, "r") as z:
                z.extractall(tmp)

            # copiar contenido
            for root, dirs, files in os.walk(tmp):
                rel = os.path.relpath(root, tmp)
                dest_root = os.path.join(BASE_DIR, rel) if rel != "." else BASE_DIR
                os.makedirs(dest_root, exist_ok=True)
                for f in files:
                    srcf = os.path.join(root, f)
                    dstf = os.path.join(dest_root, f)
                    shutil.copy2(srcf, dstf)

            shutil.rmtree(tmp, ignore_errors=True)

            messagebox.showinfo("Importar datos", "Datos importados.\n\nSe reiniciará el programa para cargar todo.")
            # reiniciar
            try:
                python = sys.executable
                os.execl(python, python, *sys.argv)
            except Exception:
                messagebox.showinfo("Importar datos", "Cerrá y volvé a abrir el programa para ver los datos importados.")
        except Exception as e:
            messagebox.showerror("Importar datos", f"No se pudo importar:\n\n{e}")


def _init_caja_excel(self):
        os.makedirs(CARPETA_CAJA, exist_ok=True)
        if os.path.exists(ARCHIVO_CAJA_XLSX):
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "CAJA"
        ws.append(["ID", "FECHA", "DESCRIPCION", "DEBE", "HABER", "SALDO", "REF"])
        wb.save(ARCHIVO_CAJA_XLSX)


def _sync_caja_excel(self):
        """Sincroniza CAJA.xlsx con caja.json (reescribe la hoja completa)."""
        self._init_caja_excel()
        wb = load_workbook(ARCHIVO_CAJA_XLSX)
        ws = wb.active
        # limpiar filas viejas
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row)
        saldo = 0.0
        for mv in self.caja.get("movs", []):
            saldo += float(mv.get("debe", 0.0) or 0.0)
            saldo -= float(mv.get("haber", 0.0) or 0.0)
            ws.append([
                int(mv.get("id", 0) or 0),
                mv.get("fecha", ""),
                mv.get("descripcion", ""),
                float(mv.get("debe", 0.0) or 0.0),
                float(mv.get("haber", 0.0) or 0.0),
                float(saldo),
                mv.get("ref", ""),
            ])
        wb.save(ARCHIVO_CAJA_XLSX)


def _save_caja(self):
        if hasattr(self, '_repo_save_caja'):
            self._repo_save_caja(self.caja)
        else:
            save_json(ARCHIVO_CAJA, self.caja)
        try:
            self._sync_caja_excel()
        except Exception:
            pass


def _caja_calc_saldo(self) -> float:
        saldo = 0.0
        for mv in self.caja.get("movs", []):
            saldo += float(mv.get("debe", 0.0) or 0.0)
            saldo -= float(mv.get("haber", 0.0) or 0.0)
        return saldo


def _caja_add_mov(self, *, descripcion: str, debe: float = 0.0, haber: float = 0.0, fecha: str | None = None, ref: str = "") -> int:
        if fecha is None:
            fecha = hoy_str()
        self.caja.setdefault("_meta", {}).setdefault("next_id", 1)
        mid = int(self.caja["_meta"]["next_id"])
        self.caja["_meta"]["next_id"] = mid + 1
        self.caja.setdefault("movs", []).append({
            "id": mid,
            "fecha": fecha,
            "descripcion": descripcion.strip(),
            "debe": float(debe),
            "haber": float(haber),
            "ref": ref,
        })
        self._save_caja()
        try:
            self._caja_refrescar()
        except Exception:
            pass
        return mid


def _caja_remove_mov(self, mov_id: int | None = None, *, ref: str = "", fecha: str = "", haber: float | None = None, debe: float | None = None, desc_prefix: str = ""):
        """Elimina un movimiento de caja por id o por coincidencia."""
        if mov_id is not None:
            self.caja["movs"] = [m for m in self.caja.get("movs", []) if int(m.get("id", -1)) != int(mov_id)]
            self._save_caja()
            try:
                self._caja_refrescar()
            except Exception:
                pass
            return

        movs = self.caja.get("movs", [])
        out = []
        removed = False
        for m in movs:
            if removed:
                out.append(m); continue
            ok = True
            if ref and str(m.get("ref", "")) != ref: ok = False
            if fecha and str(m.get("fecha", "")) != fecha: ok = False
            if haber is not None and abs(float(m.get("haber", 0.0) or 0.0) - float(haber)) > 0.0001: ok = False
            if debe is not None and abs(float(m.get("debe", 0.0) or 0.0) - float(debe)) > 0.0001: ok = False
            if desc_prefix and not str(m.get("descripcion", "")).startswith(desc_prefix): ok = False
            if ok:
                removed = True
                continue
            out.append(m)
        self.caja["movs"] = out
        self._save_caja()
        try:
            self._caja_refrescar()
        except Exception:
            pass


def _crear_tab_compras(self):
        frame = tk.Frame(self.notebook)
        self.notebook.add(frame, text="Compras")

        top = tk.Frame(frame)
        top.pack(fill="x", padx=10, pady=6)

        fila_filtro = tk.Frame(top)
        fila_filtro.pack(fill="x")
        tk.Label(fila_filtro, text="Proveedor filtro:").pack(side="left")
        self.compras_filtro_prov = tk.StringVar(value="Todos")
        provs = self._nombres_proveedores(incluir_todos=True)
        self.compras_prov_filtro_combo = ttk.Combobox(fila_filtro, textvariable=self.compras_filtro_prov, values=provs, width=30, state="readonly")
        self.compras_prov_filtro_combo.pack(side="left", padx=6)
        self.compras_prov_filtro_combo.bind("<<ComboboxSelected>>", lambda e: self._compras_refrescar())

        fila_acciones = tk.Frame(top)
        fila_acciones.pack(fill="x", pady=(6, 0))
        tk.Button(fila_acciones, text="Refrescar", command=self._compras_refrescar).pack(side="left", padx=(0, 6))
        tk.Button(fila_acciones, text="Reportes compras…", command=self._compras_ver_reportes).pack(side="left", padx=(0, 6))
        tk.Button(fila_acciones, text="Generar pedido PDF", command=self._compras_generar_pedido_pdf).pack(side="left")

        # Manual arriba
        form = tk.LabelFrame(frame, text="Agregar compra manual")
        form.pack(fill="x", padx=10, pady=(0,10))

        self.compra_prov_var = tk.StringVar(value="")
        self.compra_cod_var = tk.StringVar(value="")
        self.compra_desc_var = tk.StringVar(value="")
        self.compra_cant_var = tk.StringVar(value="1")
        self.compra_costo_var = tk.StringVar(value="0")
        self.compra_total_var = tk.StringVar(value="0,00")
        self.compra_obs_var = tk.StringVar(value="")

        provs2 = self._nombres_proveedores()
        tk.Label(form, text="Proveedor").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        self.compra_prov_combo = ttk.Combobox(form, textvariable=self.compra_prov_var, values=provs2, width=28)
        self.compra_prov_combo.grid(row=1, column=0, padx=6, pady=4)
        tk.Label(form, text="Código").grid(row=0, column=1, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.compra_cod_var, width=16).grid(row=1, column=1, padx=6, pady=4)
        tk.Label(form, text="Descripción").grid(row=0, column=2, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.compra_desc_var, width=40).grid(row=1, column=2, padx=6, pady=4)
        tk.Label(form, text="Cantidad").grid(row=0, column=3, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.compra_cant_var, width=8).grid(row=1, column=3, padx=6, pady=4)
        tk.Label(form, text="Costo unit.").grid(row=0, column=4, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.compra_costo_var, width=12).grid(row=1, column=4, padx=6, pady=4)
        tk.Label(form, text="Total costo").grid(row=0, column=5, sticky="w", padx=6, pady=4)
        tk.Label(form, textvariable=self.compra_total_var, width=14, anchor='e').grid(row=1, column=5, padx=6, pady=4, sticky='w')
        tk.Label(form, text="Obs").grid(row=0, column=6, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.compra_obs_var, width=24).grid(row=1, column=6, padx=6, pady=4)

        def add_manual():
            prov = (self.compra_prov_var.get() or "").strip()
            if not prov:
                messagebox.showwarning("Compras", "Seleccioná un proveedor.")
                return
            cod = self.compra_cod_var.get()
            desc = self.compra_desc_var.get()
            cant = safe_float(self.compra_cant_var.get() or "1")
            costo_unitario = safe_float(self.compra_costo_var.get() or "0")
            obs = self.compra_obs_var.get()
            self._compras_add(proveedor=prov, codigo=cod, descripcion=desc, cantidad=cant, obs=obs, costo_unitario=costo_unitario)
            self.compra_cod_var.set("")
            self.compra_desc_var.set("")
            self.compra_cant_var.set("1")
            self.compra_costo_var.set("0")
            self.compra_total_var.set("0,00")
            self.compra_obs_var.set("")

        def _compras_total_recalc(*_):
            total = safe_float(self.compra_cant_var.get() or "0") * safe_float(self.compra_costo_var.get() or "0")
            try:
                self.compra_total_var.set(fmt_money_es(total))
            except Exception:
                pass

        try:
            self.compra_cant_var.trace_add("write", _compras_total_recalc)
            self.compra_costo_var.trace_add("write", _compras_total_recalc)
        except Exception:
            pass
        _compras_total_recalc()

        tk.Button(form, text="Agregar", command=add_manual).grid(row=1, column=7, padx=6, pady=4)

        # Tabla
        cont = tk.Frame(frame)
        cont.pack(fill="both", expand=True, padx=10, pady=10)

        self.compras_tree = ttk.Treeview(cont, columns=("fecha","pedido","prov","cod","desc","cant","costo_u","costo_t","obs","estado"), show="headings")
        cols = [
            ("fecha","FECHA",90),
            ("pedido","PEDIDO",110),
            ("prov","PROVEEDOR",180),
            ("cod","CODIGO",110),
            ("desc","DESCRIPCION",260),
            ("cant","CANT",70),
            ("costo_u","COSTO U.",95),
            ("costo_t","COSTO TOTAL",110),
            ("obs","OBS",160),
            ("estado","ESTADO",100),
        ]
        for c,t,w in cols:
            self.compras_tree.heading(c, text=t)
            self.compras_tree.column(c, width=w, anchor=("w" if c in ("fecha","pedido","prov","cod","desc","obs","estado") else "e"))

        vsb = ttk.Scrollbar(cont, orient="vertical", command=self.compras_tree.yview)
        hsb = ttk.Scrollbar(cont, orient="horizontal", command=self.compras_tree.xview)
        self.compras_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.compras_tree.pack(side="top", fill="both", expand=True)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")

        btns = tk.Frame(frame)
        btns.pack(fill="x", padx=10, pady=(0,10))
        tk.Button(btns, text="Marcar comprado", command=self._compras_marcar_comprado).pack(side="left")
        tk.Button(btns, text="Eliminar", command=self._compras_borrar).pack(side="left", padx=6)

        self._compras_refrescar()



def _compras_rep_proveedores_vals(self):
        vals = ['Todos']
        try:
            nombres = sorted({str((it or {}).get('proveedor', '') or '').strip() for it in ((getattr(self, 'compras', {}) or {}).get('items', []) or []) if str((it or {}).get('proveedor', '') or '').strip()}, key=lambda x: x.casefold())
            vals.extend(nombres)
        except Exception:
            pass
        return vals


def _compras_rep_rubros_vals(self):
        vals = ['Todos']
        try:
            rubros = sorted({str((it or {}).get('rubro', '') or '').strip() for it in ((getattr(self, 'productos', {}) or {}).get('items', []) or []) if str((it or {}).get('rubro', '') or '').strip()}, key=lambda x: x.casefold())
            vals.extend(rubros)
        except Exception:
            pass
        return vals


def _compras_rep_parse_filtros(self, parent=None):
        desde_txt = str(getattr(self, 'compras_rep_desde_var', tk.StringVar(value='')).get() or '').strip()
        hasta_txt = str(getattr(self, 'compras_rep_hasta_var', tk.StringVar(value='')).get() or '').strip()
        if desde_txt and parse_fecha_ddmmyyyy(desde_txt) is None:
            messagebox.showwarning('Reportes de compras', 'La fecha desde debe estar en formato DD/MM/AAAA.', parent=parent)
            return None
        if hasta_txt and parse_fecha_ddmmyyyy(hasta_txt) is None:
            messagebox.showwarning('Reportes de compras', 'La fecha hasta debe estar en formato DD/MM/AAAA.', parent=parent)
            return None
        desde_dt = parse_fecha_ddmmyyyy(desde_txt) if desde_txt else None
        hasta_dt = parse_fecha_ddmmyyyy(hasta_txt) if hasta_txt else None
        if desde_dt is not None and hasta_dt is not None and desde_dt > hasta_dt:
            messagebox.showwarning('Reportes de compras', 'La fecha desde no puede ser mayor que la fecha hasta.', parent=parent)
            return None
        proveedor = str(getattr(self, 'compras_rep_proveedor_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos'
        rubro = str(getattr(self, 'compras_rep_rubro_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos'
        tipo = str(getattr(self, 'compras_rep_tipo_var', tk.StringVar(value='Mensual')).get() or 'Mensual').strip() or 'Mensual'
        return {
            'fecha_desde': desde_txt,
            'fecha_hasta': hasta_txt,
            'proveedor': proveedor,
            'rubro': rubro,
            'tipo': tipo,
        }


def _compras_rep_limpiar_tree(self, tree):
        try:
            tree.delete(*tree.get_children())
        except Exception:
            pass


def _compras_rep_config_tree(self, tree, spec):
        cols = [c[0] for c in spec]
        tree.configure(columns=cols, show='headings')
        for col, title, width, anchor in spec:
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor=anchor)


def _compras_rep_render_proveedor(self, silent=True):
        filtros = self._compras_rep_parse_filtros(getattr(self, '_compras_rep_win', None))
        if filtros is None:
            return
        tree = self.compras_rep_tree_proveedor
        spec = [
            ('proveedor', 'PROVEEDOR', 230, 'w'),
            ('cuit', 'CUIT', 130, 'w'),
            ('compras', 'COMPRAS', 85, 'e'),
            ('pedidos', 'PEDIDOS', 85, 'e'),
            ('productos', 'PRODUCTOS', 90, 'e'),
            ('rubros', 'RUBROS', 80, 'e'),
            ('cantidad', 'CANTIDAD', 90, 'e'),
            ('base', 'BASE', 110, 'e'),
            ('iva', 'IVA', 110, 'e'),
            ('total', 'TOTAL', 115, 'e'),
            ('ultima', 'ÚLTIMA FECHA', 105, 'w'),
        ]
        self._compras_rep_config_tree(tree, spec)
        self._compras_rep_limpiar_tree(tree)
        data = compras_reporte_por_proveedor(
            self,
            fecha_desde=filtros['fecha_desde'],
            fecha_hasta=filtros['fecha_hasta'],
            proveedor=filtros['proveedor'],
            rubro=filtros['rubro'],
        )
        rows_export = []
        for i, row in enumerate(data.get('rows') or []):
            vals = (
                row.get('proveedor', ''),
                row.get('cuit', ''),
                int(row.get('compras', 0) or 0),
                int(row.get('pedidos', 0) or 0),
                int(row.get('productos', 0) or 0),
                int(row.get('rubros', 0) or 0),
                f"{safe_float(row.get('cantidad', 0)):.2f}",
                '$ ' + fmt_money_es(safe_float(row.get('costo_base', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('iva', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('costo_total', 0))),
                row.get('ultima_fecha', ''),
            )
            tree.insert('', 'end', iid=f'crep_prov_{i}', values=vals)
            rows_export.append(vals)
        self.compras_rep_export_headers = [title for _, title, _, _ in spec]
        self.compras_rep_export_rows = rows_export
        self.compras_rep_export_slug = 'compras_proveedor'
        self.compras_rep_resumen_var.set(
            f"Compras por proveedor: total $ {fmt_money_es(safe_float(data.get('costo_total', 0)))} | compras: {int(data.get('cantidad_compras', 0) or 0)} | proveedores: {int(data.get('cantidad_proveedores', 0) or 0)}"
        )
        if not silent:
            if not rows_export:
                messagebox.showinfo('Reportes de compras', 'No hay compras compradas para el filtro seleccionado.', parent=getattr(self, '_compras_rep_win', None))
            else:
                messagebox.showinfo('Reportes de compras', f"Reporte generado correctamente.\n\nProveedores: {int(data.get('cantidad_proveedores', 0) or 0)}\nCompras: {int(data.get('cantidad_compras', 0) or 0)}\nTotal: $ {fmt_money_es(safe_float(data.get('costo_total', 0)))}", parent=getattr(self, '_compras_rep_win', None))


def _compras_rep_render_periodo(self, silent=True):
        filtros = self._compras_rep_parse_filtros(getattr(self, '_compras_rep_win', None))
        if filtros is None:
            return
        tree = self.compras_rep_tree_periodo
        spec = [
            ('periodo', 'PERÍODO', 170, 'w'),
            ('compras', 'COMPRAS', 85, 'e'),
            ('pedidos', 'PEDIDOS', 85, 'e'),
            ('proveedores', 'PROVEEDORES', 95, 'e'),
            ('rubros', 'RUBROS', 80, 'e'),
            ('cantidad', 'CANTIDAD', 95, 'e'),
            ('base', 'BASE', 115, 'e'),
            ('iva', 'IVA', 115, 'e'),
            ('total', 'TOTAL', 120, 'e'),
        ]
        self._compras_rep_config_tree(tree, spec)
        self._compras_rep_limpiar_tree(tree)
        data = compras_reporte_por_periodo(
            self,
            fecha_desde=filtros['fecha_desde'],
            fecha_hasta=filtros['fecha_hasta'],
            tipo=filtros['tipo'],
            proveedor=filtros['proveedor'],
            rubro=filtros['rubro'],
        )
        rows_export = []
        for i, row in enumerate(data.get('rows') or []):
            vals = (
                row.get('periodo', ''),
                int(row.get('compras', 0) or 0),
                int(row.get('pedidos', 0) or 0),
                int(row.get('proveedores', 0) or 0),
                int(row.get('rubros', 0) or 0),
                f"{safe_float(row.get('cantidad', 0)):.2f}",
                '$ ' + fmt_money_es(safe_float(row.get('costo_base', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('iva', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('costo_total', 0))),
            )
            tree.insert('', 'end', iid=f'crep_per_{i}', values=vals)
            rows_export.append(vals)
        self.compras_rep_export_headers = [title for _, title, _, _ in spec]
        self.compras_rep_export_rows = rows_export
        self.compras_rep_export_slug = f"compras_periodo_{filtros['tipo'].strip().lower()}"
        self.compras_rep_resumen_var.set(
            f"Compras por período: total $ {fmt_money_es(safe_float(data.get('costo_total', 0)))} | compras: {int(data.get('cantidad_compras', 0) or 0)} | períodos: {int(data.get('cantidad_periodos', 0) or 0)}"
        )
        if not silent:
            if not rows_export:
                messagebox.showinfo('Reportes de compras', 'No hay compras compradas para el filtro seleccionado.', parent=getattr(self, '_compras_rep_win', None))
            else:
                messagebox.showinfo('Reportes de compras', f"Reporte generado correctamente.\n\nPeríodos: {int(data.get('cantidad_periodos', 0) or 0)}\nCompras: {int(data.get('cantidad_compras', 0) or 0)}\nTotal: $ {fmt_money_es(safe_float(data.get('costo_total', 0)))}", parent=getattr(self, '_compras_rep_win', None))


def _compras_rep_render_rubro(self, silent=True):
        filtros = self._compras_rep_parse_filtros(getattr(self, '_compras_rep_win', None))
        if filtros is None:
            return
        tree = self.compras_rep_tree_rubro
        spec = [
            ('rubro', 'RUBRO', 210, 'w'),
            ('compras', 'COMPRAS', 85, 'e'),
            ('pedidos', 'PEDIDOS', 85, 'e'),
            ('proveedores', 'PROVEEDORES', 95, 'e'),
            ('productos', 'PRODUCTOS', 90, 'e'),
            ('cantidad', 'CANTIDAD', 95, 'e'),
            ('base', 'BASE', 115, 'e'),
            ('iva', 'IVA', 115, 'e'),
            ('total', 'TOTAL', 120, 'e'),
            ('ultima', 'ÚLTIMA FECHA', 105, 'w'),
        ]
        self._compras_rep_config_tree(tree, spec)
        self._compras_rep_limpiar_tree(tree)
        data = compras_reporte_por_rubro(
            self,
            fecha_desde=filtros['fecha_desde'],
            fecha_hasta=filtros['fecha_hasta'],
            proveedor=filtros['proveedor'],
            rubro=filtros['rubro'],
        )
        rows_export = []
        for i, row in enumerate(data.get('rows') or []):
            vals = (
                row.get('rubro', ''),
                int(row.get('compras', 0) or 0),
                int(row.get('pedidos', 0) or 0),
                int(row.get('proveedores', 0) or 0),
                int(row.get('productos', 0) or 0),
                f"{safe_float(row.get('cantidad', 0)):.2f}",
                '$ ' + fmt_money_es(safe_float(row.get('costo_base', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('iva', 0))),
                '$ ' + fmt_money_es(safe_float(row.get('costo_total', 0))),
                row.get('ultima_fecha', ''),
            )
            tree.insert('', 'end', iid=f'crep_rub_{i}', values=vals)
            rows_export.append(vals)
        self.compras_rep_export_headers = [title for _, title, _, _ in spec]
        self.compras_rep_export_rows = rows_export
        self.compras_rep_export_slug = 'compras_rubro'
        self.compras_rep_resumen_var.set(
            f"Compras por rubro: total $ {fmt_money_es(safe_float(data.get('costo_total', 0)))} | compras: {int(data.get('cantidad_compras', 0) or 0)} | rubros: {int(data.get('cantidad_rubros', 0) or 0)}"
        )
        if not silent:
            if not rows_export:
                messagebox.showinfo('Reportes de compras', 'No hay compras compradas para el filtro seleccionado.', parent=getattr(self, '_compras_rep_win', None))
            else:
                messagebox.showinfo('Reportes de compras', f"Reporte generado correctamente.\n\nRubros: {int(data.get('cantidad_rubros', 0) or 0)}\nCompras: {int(data.get('cantidad_compras', 0) or 0)}\nTotal: $ {fmt_money_es(safe_float(data.get('costo_total', 0)))}", parent=getattr(self, '_compras_rep_win', None))


def _compras_rep_generar(self, silent=True):
        nb = getattr(self, 'compras_rep_nb', None)
        if nb is None:
            return
        tab_id = nb.select()
        actual = nb.tab(tab_id, 'text') if tab_id else 'Por proveedor'
        if actual == 'Por período':
            self._compras_rep_render_periodo(silent=silent)
        elif actual == 'Por rubro':
            self._compras_rep_render_rubro(silent=silent)
        else:
            self._compras_rep_render_proveedor(silent=silent)


def _compras_rep_export_excel(self):
        rows = list(getattr(self, 'compras_rep_export_rows', []) or [])
        headers = list(getattr(self, 'compras_rep_export_headers', []) or [])
        if not rows or not headers:
            messagebox.showwarning('Reportes de compras', 'No hay datos para exportar.', parent=getattr(self, '_compras_rep_win', None))
            return
        carpeta = os.path.join(BASE_DIR, 'REPORTES', 'COMPRAS')
        try:
            os.makedirs(carpeta, exist_ok=True)
        except Exception:
            carpeta = os.path.join(os.getcwd(), 'REPORTES', 'COMPRAS')
            os.makedirs(carpeta, exist_ok=True)
        slug = sanitize_name(str(getattr(self, 'compras_rep_export_slug', 'compras')).replace(' ', '_')) or 'compras'
        filtros = self._compras_rep_parse_filtros(getattr(self, '_compras_rep_win', None)) or {}
        desde = sanitize_name(str(filtros.get('fecha_desde', '') or '').replace('/', '-'))
        hasta = sanitize_name(str(filtros.get('fecha_hasta', '') or '').replace('/', '-'))
        ts = datetime.now().strftime('%Y%m%d_%H%M%S')
        partes = [slug]
        if desde:
            partes.append('desde_' + desde)
        if hasta:
            partes.append('hasta_' + hasta)
        partes.append(ts)
        filepath = os.path.join(carpeta, '_'.join(partes) + '.xlsx')
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = 'Reporte'
            ws.append(headers)
            for row in rows:
                ws.append(list(row))
            wb.save(filepath)
            messagebox.showinfo('Reportes de compras', 'Reporte guardado en:\n\n' + filepath, parent=getattr(self, '_compras_rep_win', None))
        except Exception as exc:
            messagebox.showerror('Reportes de compras', f'No se pudo guardar el reporte:\n\n{exc}', parent=getattr(self, '_compras_rep_win', None))


def _compras_ver_reportes(self):
        if hasattr(self, '_compras_rep_win') and self._compras_rep_win is not None:
            try:
                if self._compras_rep_win.winfo_exists():
                    self._compras_rep_win.deiconify()
                    self._compras_rep_win.lift()
                    self._compras_rep_win.focus_force()
                    self._compras_rep_generar(True)
                    return
            except Exception:
                pass
        win = tk.Toplevel(self)
        self._compras_rep_win = win
        win.title('Reportes de compras')
        try:
            win.transient(self)
        except Exception:
            pass
        try:
            win.geometry('1180x620')
            win.minsize(980, 520)
        except Exception:
            pass

        filtros = tk.LabelFrame(win, text='Filtros')
        filtros.pack(fill='x', padx=10, pady=10)

        tk.Label(filtros, text='Desde').grid(row=0, column=0, sticky='w', padx=6, pady=4)
        self.compras_rep_desde_var = tk.StringVar(value='')
        tk.Entry(filtros, textvariable=self.compras_rep_desde_var, width=14).grid(row=0, column=1, sticky='w', padx=6, pady=4)
        tk.Label(filtros, text='Hasta').grid(row=0, column=2, sticky='w', padx=6, pady=4)
        self.compras_rep_hasta_var = tk.StringVar(value='')
        tk.Entry(filtros, textvariable=self.compras_rep_hasta_var, width=14).grid(row=0, column=3, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Proveedor').grid(row=0, column=4, sticky='w', padx=6, pady=4)
        self.compras_rep_proveedor_var = tk.StringVar(value='Todos')
        self.compras_rep_proveedor_combo = ttk.Combobox(filtros, textvariable=self.compras_rep_proveedor_var, values=self._compras_rep_proveedores_vals(), width=28, state='readonly')
        self.compras_rep_proveedor_combo.grid(row=0, column=5, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Rubro').grid(row=0, column=6, sticky='w', padx=6, pady=4)
        self.compras_rep_rubro_var = tk.StringVar(value='Todos')
        self.compras_rep_rubro_combo = ttk.Combobox(filtros, textvariable=self.compras_rep_rubro_var, values=self._compras_rep_rubros_vals(), width=24, state='readonly')
        self.compras_rep_rubro_combo.grid(row=0, column=7, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Período').grid(row=0, column=8, sticky='w', padx=6, pady=4)
        self.compras_rep_tipo_var = tk.StringVar(value='Mensual')
        self.compras_rep_tipo_combo = ttk.Combobox(filtros, textvariable=self.compras_rep_tipo_var, values=['Mensual', 'Semestral', 'Anual'], width=12, state='readonly')
        self.compras_rep_tipo_combo.grid(row=0, column=9, sticky='w', padx=6, pady=4)

        acciones = tk.Frame(filtros)
        acciones.grid(row=1, column=0, columnspan=10, sticky='w', padx=6, pady=(2, 4))
        tk.Button(acciones, text='Generar', command=lambda: self._compras_rep_generar(False)).pack(side='left', padx=(0, 6))
        tk.Button(acciones, text='Exportar Excel', command=self._compras_rep_export_excel).pack(side='left')

        filtros.columnconfigure(5, weight=1)
        filtros.columnconfigure(7, weight=1)

        self.compras_rep_nb = ttk.Notebook(win)
        self.compras_rep_nb.pack(fill='both', expand=True, padx=10, pady=(0, 10))

        def _make_tree(parent):
            cont = tk.Frame(parent)
            cont.pack(fill='both', expand=True, padx=10, pady=10)
            tree = ttk.Treeview(cont, columns=(), show='headings', height=16)
            vsb = ttk.Scrollbar(cont, orient='vertical', command=tree.yview)
            hsb = ttk.Scrollbar(cont, orient='horizontal', command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            tree.pack(side='left', fill='both', expand=True)
            vsb.pack(side='right', fill='y')
            hsb.pack(side='bottom', fill='x')
            return tree

        tab_prov = tk.Frame(self.compras_rep_nb)
        tab_per = tk.Frame(self.compras_rep_nb)
        tab_rub = tk.Frame(self.compras_rep_nb)
        self.compras_rep_nb.add(tab_prov, text='Por proveedor')
        self.compras_rep_nb.add(tab_per, text='Por período')
        self.compras_rep_nb.add(tab_rub, text='Por rubro')
        self.compras_rep_tree_proveedor = _make_tree(tab_prov)
        self.compras_rep_tree_periodo = _make_tree(tab_per)
        self.compras_rep_tree_rubro = _make_tree(tab_rub)

        resumen = tk.Frame(win)
        resumen.pack(fill='x', padx=10, pady=(0, 10))
        self.compras_rep_resumen_var = tk.StringVar(value='Compras por proveedor: total $ 0,00 | compras: 0 | proveedores: 0')
        tk.Label(resumen, textvariable=self.compras_rep_resumen_var, font=('Segoe UI', 11, 'bold')).pack(side='left')

        self.compras_rep_export_headers = []
        self.compras_rep_export_rows = []
        self.compras_rep_export_slug = 'compras_proveedor'

        self.compras_rep_nb.bind('<<NotebookTabChanged>>', lambda e: self._compras_rep_generar(True))
        self.compras_rep_proveedor_combo.bind('<<ComboboxSelected>>', lambda e: self._compras_rep_generar(True))
        self.compras_rep_rubro_combo.bind('<<ComboboxSelected>>', lambda e: self._compras_rep_generar(True))
        self.compras_rep_tipo_combo.bind('<<ComboboxSelected>>', lambda e: self._compras_rep_generar(True))

        self._compras_rep_generar(True)




def _caja_bancos_formas_vals(self):
        vals = ['Todos']
        try:
            extras = list(bancos_formas_disponibles(self) or [])
        except Exception:
            extras = []
        for item in ['Transferencia', 'Cheque', 'ECHEQ', 'Cheque propio', 'Cheque terceros', 'Otro']:
            if item not in extras:
                extras.append(item)
        extras = sorted({str(x or '').strip() for x in extras if str(x or '').strip()}, key=lambda x: x.casefold())
        return vals + extras


def _caja_bancos_parse_filtros(self, parent=None):
        desde_txt = str(getattr(self, 'cajab_rep_desde_var', tk.StringVar(value='')).get() or '').strip()
        hasta_txt = str(getattr(self, 'cajab_rep_hasta_var', tk.StringVar(value='')).get() or '').strip()
        if desde_txt and parse_fecha_ddmmyyyy(desde_txt) is None:
            if parent is not None:
                messagebox.showwarning('Caja y bancos', 'La fecha Desde no es válida. Usá formato DD/MM/AAAA.', parent=parent)
            return None
        if hasta_txt and parse_fecha_ddmmyyyy(hasta_txt) is None:
            if parent is not None:
                messagebox.showwarning('Caja y bancos', 'La fecha Hasta no es válida. Usá formato DD/MM/AAAA.', parent=parent)
            return None
        return {
            'fecha_desde': desde_txt,
            'fecha_hasta': hasta_txt,
            'tipo': str(getattr(self, 'cajab_rep_tipo_var', tk.StringVar(value='Mensual')).get() or 'Mensual').strip() or 'Mensual',
            'sentido': str(getattr(self, 'cajab_rep_sentido_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos',
            'forma': str(getattr(self, 'cajab_rep_forma_var', tk.StringVar(value='Todos')).get() or 'Todos').strip() or 'Todos',
            'texto': str(getattr(self, 'cajab_rep_texto_var', tk.StringVar(value='')).get() or '').strip(),
        }


def _caja_bancos_limpiar_tree(self, tree):
        try:
            tree.delete(*tree.get_children())
        except Exception:
            pass


def _caja_bancos_config_tree(self, tree, spec):
        cols = [col for col, _, _, _ in spec]
        tree.configure(columns=cols, show='headings')
        for col, title, width, anchor in spec:
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor=anchor)


def _caja_bancos_render_resumen(self, silent=True):
        filtros = self._caja_bancos_parse_filtros(getattr(self, '_cajab_rep_win', None))
        if filtros is None:
            return
        data = caja_resumen_operativo(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'])
        tree = self.cajab_rep_tree_resumen
        spec = [
            ('categoria', 'CATEGORÍA', 220, 'w'),
            ('movs', 'MOVS', 90, 'center'),
            ('ingresos', 'INGRESOS', 130, 'e'),
            ('egresos', 'EGRESOS', 130, 'e'),
            ('neto', 'NETO', 130, 'e'),
        ]
        self._caja_bancos_config_tree(tree, spec)
        self._caja_bancos_limpiar_tree(tree)
        rows_export = []
        for row in list(data.get('rows', []) or []):
            vals = (
                row.get('categoria', ''),
                int(row.get('movimientos', 0) or 0),
                fmt_money_es(safe_float(row.get('ingresos', 0))),
                fmt_money_es(safe_float(row.get('egresos', 0))),
                fmt_money_es(safe_float(row.get('neto', 0))),
            )
            tree.insert('', 'end', values=vals)
            rows_export.append([
                row.get('categoria', ''),
                int(row.get('movimientos', 0) or 0),
                safe_float(row.get('ingresos', 0)),
                safe_float(row.get('egresos', 0)),
                safe_float(row.get('neto', 0)),
            ])
        self.cajab_rep_export_headers = [title for _, title, _, _ in spec]
        self.cajab_rep_export_rows = rows_export
        self.cajab_rep_export_slug = 'caja_resumen'
        self.cajab_rep_resumen_var.set(
            'Caja resumen: saldo inicial $ {si} | ingresos $ {ing} | egresos $ {egr} | saldo final $ {sf} | saldo actual $ {sa}'.format(
                si=fmt_money_es(safe_float(data.get('saldo_inicial', 0))),
                ing=fmt_money_es(safe_float(data.get('ingresos_total', 0))),
                egr=fmt_money_es(safe_float(data.get('egresos_total', 0))),
                sf=fmt_money_es(safe_float(data.get('saldo_final', 0))),
                sa=fmt_money_es(safe_float(data.get('saldo_actual_total', 0))),
            )
        )
        if not silent and not rows_export:
            messagebox.showinfo('Caja y bancos', 'No hay movimientos de caja para el filtro seleccionado.', parent=getattr(self, '_cajab_rep_win', None))


def _caja_bancos_render_periodo(self, silent=True):
        filtros = self._caja_bancos_parse_filtros(getattr(self, '_cajab_rep_win', None))
        if filtros is None:
            return
        data = caja_reporte_por_periodo(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], tipo=filtros['tipo'])
        tree = self.cajab_rep_tree_periodo
        spec = [
            ('periodo', 'PERÍODO', 170, 'w'),
            ('movs', 'MOVS', 90, 'center'),
            ('ingresos', 'INGRESOS', 130, 'e'),
            ('egresos', 'EGRESOS', 130, 'e'),
            ('neto', 'NETO', 130, 'e'),
            ('saldo', 'SALDO CIERRE', 140, 'e'),
        ]
        self._caja_bancos_config_tree(tree, spec)
        self._caja_bancos_limpiar_tree(tree)
        rows_export = []
        for row in list(data.get('rows', []) or []):
            vals = (
                row.get('periodo', ''),
                int(row.get('movimientos', 0) or 0),
                fmt_money_es(safe_float(row.get('ingresos', 0))),
                fmt_money_es(safe_float(row.get('egresos', 0))),
                fmt_money_es(safe_float(row.get('neto', 0))),
                fmt_money_es(safe_float(row.get('saldo_cierre', 0))),
            )
            tree.insert('', 'end', values=vals)
            rows_export.append([
                row.get('periodo', ''),
                int(row.get('movimientos', 0) or 0),
                safe_float(row.get('ingresos', 0)),
                safe_float(row.get('egresos', 0)),
                safe_float(row.get('neto', 0)),
                safe_float(row.get('saldo_cierre', 0)),
            ])
        self.cajab_rep_export_headers = [title for _, title, _, _ in spec]
        self.cajab_rep_export_rows = rows_export
        self.cajab_rep_export_slug = 'caja_periodo_' + sanitize_name(str(filtros.get('tipo', 'Mensual')).lower())
        self.cajab_rep_resumen_var.set(
            'Caja por período: saldo inicial $ {si} | ingresos $ {ing} | egresos $ {egr} | saldo final $ {sf} | períodos: {cant}'.format(
                si=fmt_money_es(safe_float(data.get('saldo_inicial', 0))),
                ing=fmt_money_es(safe_float(data.get('ingresos_total', 0))),
                egr=fmt_money_es(safe_float(data.get('egresos_total', 0))),
                sf=fmt_money_es(safe_float(data.get('saldo_final', 0))),
                cant=int(data.get('cantidad_periodos', 0) or 0),
            )
        )
        if not silent and not rows_export:
            messagebox.showinfo('Caja y bancos', 'No hay movimientos de caja para el filtro seleccionado.', parent=getattr(self, '_cajab_rep_win', None))


def _caja_bancos_render_bancos_movs(self, silent=True):
        filtros = self._caja_bancos_parse_filtros(getattr(self, '_cajab_rep_win', None))
        if filtros is None:
            return
        data = bancos_reporte_movimientos(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], sentido=filtros['sentido'], forma=filtros['forma'], texto=filtros['texto'])
        tree = self.cajab_rep_tree_bancos_movs
        spec = [
            ('fecha', 'FECHA', 100, 'w'),
            ('sentido', 'SENTIDO', 90, 'center'),
            ('forma', 'FORMA', 120, 'w'),
            ('banco', 'BANCO', 130, 'w'),
            ('contraparte', 'CONTRAPARTE', 220, 'w'),
            ('detalle', 'DETALLE', 250, 'w'),
            ('ref', 'REF', 180, 'w'),
            ('monto', 'MONTO', 120, 'e'),
        ]
        self._caja_bancos_config_tree(tree, spec)
        self._caja_bancos_limpiar_tree(tree)
        rows_export = []
        for row in list(data.get('rows', []) or []):
            sentido_txt = 'Ingreso' if str(row.get('sentido', '')).casefold() == 'ingreso' else 'Egreso'
            vals = (
                row.get('fecha', ''),
                sentido_txt,
                row.get('forma', ''),
                row.get('banco', ''),
                row.get('contraparte', ''),
                row.get('detalle', ''),
                row.get('ref', ''),
                fmt_money_es(safe_float(row.get('monto', 0))),
            )
            tree.insert('', 'end', values=vals)
            rows_export.append([
                row.get('fecha', ''),
                sentido_txt,
                row.get('forma', ''),
                row.get('banco', ''),
                row.get('contraparte', ''),
                row.get('detalle', ''),
                row.get('ref', ''),
                safe_float(row.get('monto', 0)),
            ])
        self.cajab_rep_export_headers = [title for _, title, _, _ in spec]
        self.cajab_rep_export_rows = rows_export
        self.cajab_rep_export_slug = 'bancos_movimientos'
        self.cajab_rep_resumen_var.set(
            'Bancos movimientos: ingresos $ {ing} | egresos $ {egr} | neto $ {net} | ingresos: {ci} | egresos: {ce}'.format(
                ing=fmt_money_es(safe_float(data.get('ingresos_total', 0))),
                egr=fmt_money_es(safe_float(data.get('egresos_total', 0))),
                net=fmt_money_es(safe_float(data.get('neto_total', 0))),
                ci=int(data.get('cantidad_ingresos', 0) or 0),
                ce=int(data.get('cantidad_egresos', 0) or 0),
            )
        )
        if not silent and not rows_export:
            messagebox.showinfo('Caja y bancos', 'No hay movimientos bancarios para el filtro seleccionado.', parent=getattr(self, '_cajab_rep_win', None))


def _caja_bancos_render_bancos_contraparte(self, silent=True):
        filtros = self._caja_bancos_parse_filtros(getattr(self, '_cajab_rep_win', None))
        if filtros is None:
            return
        data = bancos_reporte_por_contraparte(self, fecha_desde=filtros['fecha_desde'], fecha_hasta=filtros['fecha_hasta'], sentido=filtros['sentido'], forma=filtros['forma'], texto=filtros['texto'])
        tree = self.cajab_rep_tree_bancos_contraparte
        spec = [
            ('contraparte', 'CONTRAPARTE', 240, 'w'),
            ('movs', 'MOVS', 90, 'center'),
            ('formas', 'FORMAS', 220, 'w'),
            ('ingresos', 'INGRESOS', 130, 'e'),
            ('egresos', 'EGRESOS', 130, 'e'),
            ('neto', 'NETO', 130, 'e'),
            ('ultima', 'ÚLTIMA FECHA', 110, 'center'),
        ]
        self._caja_bancos_config_tree(tree, spec)
        self._caja_bancos_limpiar_tree(tree)
        rows_export = []
        for row in list(data.get('rows', []) or []):
            vals = (
                row.get('contraparte', ''),
                int(row.get('movimientos', 0) or 0),
                row.get('formas', ''),
                fmt_money_es(safe_float(row.get('ingresos', 0))),
                fmt_money_es(safe_float(row.get('egresos', 0))),
                fmt_money_es(safe_float(row.get('neto', 0))),
                row.get('ultima_fecha', ''),
            )
            tree.insert('', 'end', values=vals)
            rows_export.append([
                row.get('contraparte', ''),
                int(row.get('movimientos', 0) or 0),
                row.get('formas', ''),
                safe_float(row.get('ingresos', 0)),
                safe_float(row.get('egresos', 0)),
                safe_float(row.get('neto', 0)),
                row.get('ultima_fecha', ''),
            ])
        self.cajab_rep_export_headers = [title for _, title, _, _ in spec]
        self.cajab_rep_export_rows = rows_export
        self.cajab_rep_export_slug = 'bancos_contraparte'
        self.cajab_rep_resumen_var.set(
            'Bancos por contraparte: ingresos $ {ing} | egresos $ {egr} | neto $ {net} | contrapartes: {cant}'.format(
                ing=fmt_money_es(safe_float(data.get('ingresos_total', 0))),
                egr=fmt_money_es(safe_float(data.get('egresos_total', 0))),
                net=fmt_money_es(safe_float(data.get('neto_total', 0))),
                cant=int(data.get('cantidad_contrapartes', 0) or 0),
            )
        )
        if not silent and not rows_export:
            messagebox.showinfo('Caja y bancos', 'No hay movimientos bancarios para el filtro seleccionado.', parent=getattr(self, '_cajab_rep_win', None))


def _caja_bancos_generar(self, silent=True):
        nb = getattr(self, 'cajab_rep_nb', None)
        if nb is None:
            return
        try:
            tab_id = nb.select()
            actual = nb.tab(tab_id, 'text') if tab_id else 'Resumen caja'
        except Exception:
            actual = 'Resumen caja'
        if actual == 'Caja por período':
            self._caja_bancos_render_periodo(silent=silent)
        elif actual == 'Bancos movimientos':
            self._caja_bancos_render_bancos_movs(silent=silent)
        elif actual == 'Bancos por contraparte':
            self._caja_bancos_render_bancos_contraparte(silent=silent)
        else:
            self._caja_bancos_render_resumen(silent=silent)


def _caja_bancos_export_excel(self):
        rows = list(getattr(self, 'cajab_rep_export_rows', []) or [])
        headers = list(getattr(self, 'cajab_rep_export_headers', []) or [])
        if not rows or not headers:
            messagebox.showwarning('Caja y bancos', 'No hay datos para exportar.', parent=getattr(self, '_cajab_rep_win', None))
            return
        carpeta = os.path.join(BASE_DIR, 'REPORTES', 'CAJA_BANCOS')
        try:
            os.makedirs(carpeta, exist_ok=True)
        except Exception:
            carpeta = os.path.join(os.getcwd(), 'REPORTES', 'CAJA_BANCOS')
            os.makedirs(carpeta, exist_ok=True)
        slug = sanitize_name(str(getattr(self, 'cajab_rep_export_slug', 'caja_bancos')).replace(' ', '_')) or 'caja_bancos'
        filtros = self._caja_bancos_parse_filtros(getattr(self, '_cajab_rep_win', None)) or {}
        desde = sanitize_name(str(filtros.get('fecha_desde', '') or '').replace('/', '-'))
        hasta = sanitize_name(str(filtros.get('fecha_hasta', '') or '').replace('/', '-'))
        ts = datetime.now().strftime('%Y%m%d_%H%M%S')
        partes = [slug]
        if desde:
            partes.append('desde_' + desde)
        if hasta:
            partes.append('hasta_' + hasta)
        partes.append(ts)
        filepath = os.path.join(carpeta, '_'.join(partes) + '.xlsx')
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = 'Reporte'
            ws.append(headers)
            for row in rows:
                ws.append(list(row))
            wb.save(filepath)
            messagebox.showinfo('Caja y bancos', 'Reporte guardado en:\n\n' + filepath, parent=getattr(self, '_cajab_rep_win', None))
        except Exception as exc:
            messagebox.showerror('Caja y bancos', f'No se pudo guardar el reporte:\n\n{exc}', parent=getattr(self, '_cajab_rep_win', None))


def _caja_ver_reportes(self):
        if hasattr(self, '_cajab_rep_win') and self._cajab_rep_win is not None:
            try:
                if self._cajab_rep_win.winfo_exists():
                    self._cajab_rep_forma_combo['values'] = self._caja_bancos_formas_vals()
                    self._cajab_rep_win.deiconify()
                    self._cajab_rep_win.lift()
                    self._cajab_rep_win.focus_force()
                    self._caja_bancos_generar(True)
                    return
            except Exception:
                pass
        win = tk.Toplevel(self)
        self._cajab_rep_win = win
        win.title('Caja y bancos')
        try:
            win.transient(self)
        except Exception:
            pass
        try:
            win.geometry('1220x660')
            win.minsize(1020, 560)
        except Exception:
            pass

        filtros = tk.LabelFrame(win, text='Filtros')
        filtros.pack(fill='x', padx=10, pady=10)

        tk.Label(filtros, text='Desde').grid(row=0, column=0, sticky='w', padx=6, pady=4)
        self.cajab_rep_desde_var = tk.StringVar(value='')
        tk.Entry(filtros, textvariable=self.cajab_rep_desde_var, width=14).grid(row=0, column=1, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Hasta').grid(row=0, column=2, sticky='w', padx=6, pady=4)
        self.cajab_rep_hasta_var = tk.StringVar(value='')
        tk.Entry(filtros, textvariable=self.cajab_rep_hasta_var, width=14).grid(row=0, column=3, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Período').grid(row=0, column=4, sticky='w', padx=6, pady=4)
        self.cajab_rep_tipo_var = tk.StringVar(value='Mensual')
        self._cajab_rep_tipo_combo = ttk.Combobox(filtros, textvariable=self.cajab_rep_tipo_var, values=['Mensual', 'Semestral', 'Anual'], width=12, state='readonly')
        self._cajab_rep_tipo_combo.grid(row=0, column=5, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Sentido banco').grid(row=0, column=6, sticky='w', padx=6, pady=4)
        self.cajab_rep_sentido_var = tk.StringVar(value='Todos')
        self._cajab_rep_sentido_combo = ttk.Combobox(filtros, textvariable=self.cajab_rep_sentido_var, values=['Todos', 'Ingreso', 'Egreso'], width=12, state='readonly')
        self._cajab_rep_sentido_combo.grid(row=0, column=7, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Forma banco').grid(row=1, column=0, sticky='w', padx=6, pady=4)
        self.cajab_rep_forma_var = tk.StringVar(value='Todos')
        self._cajab_rep_forma_combo = ttk.Combobox(filtros, textvariable=self.cajab_rep_forma_var, values=self._caja_bancos_formas_vals(), width=22, state='readonly')
        self._cajab_rep_forma_combo.grid(row=1, column=1, columnspan=2, sticky='w', padx=6, pady=4)

        tk.Label(filtros, text='Buscar').grid(row=1, column=3, sticky='w', padx=6, pady=4)
        self.cajab_rep_texto_var = tk.StringVar(value='')
        tk.Entry(filtros, textvariable=self.cajab_rep_texto_var, width=40).grid(row=1, column=4, columnspan=3, sticky='we', padx=6, pady=4)

        acciones = tk.Frame(filtros)
        acciones.grid(row=1, column=7, sticky='e', padx=6, pady=4)
        tk.Button(acciones, text='Generar', command=lambda: self._caja_bancos_generar(False)).pack(side='left', padx=(0, 6))
        tk.Button(acciones, text='Exportar Excel', command=self._caja_bancos_export_excel).pack(side='left', padx=(0, 6))
        tk.Button(acciones, text='Limpiar', command=lambda: [self.cajab_rep_desde_var.set(''), self.cajab_rep_hasta_var.set(''), self.cajab_rep_tipo_var.set('Mensual'), self.cajab_rep_sentido_var.set('Todos'), self.cajab_rep_forma_var.set('Todos'), self.cajab_rep_texto_var.set(''), self._caja_bancos_generar(True)]).pack(side='left')

        filtros.columnconfigure(4, weight=1)
        filtros.columnconfigure(5, weight=1)

        self.cajab_rep_nb = ttk.Notebook(win)
        self.cajab_rep_nb.pack(fill='both', expand=True, padx=10, pady=(0, 10))

        def _make_tree(parent):
            cont = tk.Frame(parent)
            cont.pack(fill='both', expand=True, padx=10, pady=10)
            tree = ttk.Treeview(cont, columns=(), show='headings', height=16)
            vsb = ttk.Scrollbar(cont, orient='vertical', command=tree.yview)
            hsb = ttk.Scrollbar(cont, orient='horizontal', command=tree.xview)
            tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            tree.pack(side='left', fill='both', expand=True)
            vsb.pack(side='right', fill='y')
            hsb.pack(side='bottom', fill='x')
            return tree

        tab_res = tk.Frame(self.cajab_rep_nb)
        tab_per = tk.Frame(self.cajab_rep_nb)
        tab_mov = tk.Frame(self.cajab_rep_nb)
        tab_con = tk.Frame(self.cajab_rep_nb)
        self.cajab_rep_nb.add(tab_res, text='Resumen caja')
        self.cajab_rep_nb.add(tab_per, text='Caja por período')
        self.cajab_rep_nb.add(tab_mov, text='Bancos movimientos')
        self.cajab_rep_nb.add(tab_con, text='Bancos por contraparte')
        self.cajab_rep_tree_resumen = _make_tree(tab_res)
        self.cajab_rep_tree_periodo = _make_tree(tab_per)
        self.cajab_rep_tree_bancos_movs = _make_tree(tab_mov)
        self.cajab_rep_tree_bancos_contraparte = _make_tree(tab_con)

        resumen = tk.Frame(win)
        resumen.pack(fill='x', padx=10, pady=(0, 10))
        self.cajab_rep_resumen_var = tk.StringVar(value='Caja y bancos')
        tk.Label(resumen, textvariable=self.cajab_rep_resumen_var, font=('Segoe UI', 11, 'bold')).pack(side='left')

        self.cajab_rep_export_headers = []
        self.cajab_rep_export_rows = []
        self.cajab_rep_export_slug = 'caja_resumen'

        self.cajab_rep_nb.bind('<<NotebookTabChanged>>', lambda e: self._caja_bancos_generar(True))
        self._cajab_rep_tipo_combo.bind('<<ComboboxSelected>>', lambda e: self._caja_bancos_generar(True))
        self._cajab_rep_sentido_combo.bind('<<ComboboxSelected>>', lambda e: self._caja_bancos_generar(True))
        self._cajab_rep_forma_combo.bind('<<ComboboxSelected>>', lambda e: self._caja_bancos_generar(True))

        self._caja_bancos_generar(True)

def _crear_tab_caja(self):
        frame = tk.Frame(self.notebook)
        self.notebook.add(frame, text="Caja")

        top = tk.Frame(frame)
        top.pack(fill="x", padx=10, pady=6)

        self.caja_fecha_var = tk.StringVar(value=hoy_str())
        tk.Label(top, text="Fecha:").pack(side="left")
        tk.Label(top, textvariable=self.caja_fecha_var, font=("Segoe UI", 10, "bold")).pack(side="left", padx=6)

        self.caja_saldo_var = tk.StringVar(value="0.00")
        tk.Label(top, text="Saldo en caja: $").pack(side="right")
        tk.Label(top, textvariable=self.caja_saldo_var, font=("Segoe UI", 11, "bold")).pack(side="right", padx=6)

        def tick():
            try:
                self.caja_fecha_var.set(hoy_str())
            except Exception:
                pass
            self.after(2000, tick)
        tick()

        # Formulario manual arriba
        form = tk.LabelFrame(frame, text="Agregar movimiento manual")
        form.pack(fill="x", padx=10, pady=(0,10))

        self.caja_desc_var = tk.StringVar(value="")
        self.caja_debe_var = tk.StringVar(value="")
        self.caja_haber_var = tk.StringVar(value="")

        tk.Label(form, text="Descripción").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.caja_desc_var, width=45).grid(row=1, column=0, padx=6, pady=4)

        tk.Label(form, text="Debe (+)").grid(row=0, column=1, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.caja_debe_var, width=12).grid(row=1, column=1, padx=6, pady=4)

        tk.Label(form, text="Haber (-)").grid(row=0, column=2, sticky="w", padx=6, pady=4)
        tk.Entry(form, textvariable=self.caja_haber_var, width=12).grid(row=1, column=2, padx=6, pady=4)

        acciones_caja_1 = tk.Frame(form)
        acciones_caja_1.grid(row=1, column=3, columnspan=3, sticky="w", padx=6, pady=4)
        tk.Button(acciones_caja_1, text="Agregar", command=self._caja_agregar_manual).pack(side="left", padx=(0, 6))
        tk.Button(acciones_caja_1, text="Eliminar movimiento", command=self._caja_borrar_mov).pack(side="left", padx=(0, 6))
        tk.Button(acciones_caja_1, text="Refrescar", command=self._caja_refrescar).pack(side="left")

        acciones_caja_2 = tk.Frame(form)
        acciones_caja_2.grid(row=2, column=0, columnspan=6, sticky="w", padx=6, pady=(0, 6))
        tk.Button(acciones_caja_2, text="Imprimir", command=self._caja_imprimir).pack(side="left", padx=(0, 6))
        tk.Button(acciones_caja_2, text="Reportes caja/bancos...", command=self._caja_ver_reportes).pack(side="left")

        # Buscador por fechas (para ver movimientos por mes, por rango o por año)
        filtros = tk.LabelFrame(frame, text="Buscador por fechas")
        filtros.pack(fill="x", padx=10, pady=(0,10))

        anio_actual = datetime.now().year
        anios = [str(a) for a in range(anio_actual-10, anio_actual+2)]

        self.caja_filtro_var = tk.StringVar(value="Todo")
        self.caja_mes_var = tk.StringVar(value="")
        self.caja_anio_var = tk.StringVar(value=str(anio_actual))
        self.caja_desde_var = tk.StringVar(value="")
        self.caja_hasta_var = tk.StringVar(value="")

        tk.Label(filtros, text="Filtro:").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        combo_filtro = ttk.Combobox(
            filtros,
            textvariable=self.caja_filtro_var,
            values=["Todo", "Mes", "Rango", "Año"],
            width=12,
            state="readonly"
        )
        combo_filtro.grid(row=0, column=1, sticky="w", padx=6, pady=4)

        tk.Label(filtros, text="Mes:").grid(row=0, column=2, sticky="w", padx=6, pady=4)
        combo_mes = ttk.Combobox(
            filtros,
            textvariable=self.caja_mes_var,
            values=[f"{m:02d}" for m in range(1, 13)],
            width=5,
            state="readonly"
        )
        combo_mes.grid(row=0, column=3, sticky="w", padx=6, pady=4)

        tk.Label(filtros, text="Año:").grid(row=0, column=4, sticky="w", padx=6, pady=4)
        combo_anio = ttk.Combobox(
            filtros,
            textvariable=self.caja_anio_var,
            values=anios,
            width=7,
            state="readonly"
        )
        combo_anio.grid(row=0, column=5, sticky="w", padx=6, pady=4)

        tk.Label(filtros, text="Desde:").grid(row=1, column=0, sticky="w", padx=6, pady=4)
        f_desde = tk.Frame(filtros)
        f_desde.grid(row=1, column=1, sticky="w", padx=6, pady=4)
        ent_desde = ttk.Entry(f_desde, textvariable=self.caja_desde_var, width=12, state="readonly")
        ent_desde.pack(side="left")
        tk.Button(
            f_desde,
            text="📅",
            width=2,
            command=lambda: self._open_date_picker(self.caja_desde_var)
        ).pack(side="left", padx=(4, 0))

        tk.Label(filtros, text="Hasta:").grid(row=1, column=2, sticky="w", padx=6, pady=4)
        f_hasta = tk.Frame(filtros)
        f_hasta.grid(row=1, column=3, sticky="w", padx=6, pady=4)
        ent_hasta = ttk.Entry(f_hasta, textvariable=self.caja_hasta_var, width=12, state="readonly")
        ent_hasta.pack(side="left")
        tk.Button(
            f_hasta,
            text="📅",
            width=2,
            command=lambda: self._open_date_picker(self.caja_hasta_var)
        ).pack(side="left", padx=(4, 0))

        def _caja_filtro_aplicar(*_):
            # Autocompletar valores razonables cuando el usuario elige "Mes" o "Año"
            try:
                f = (self.caja_filtro_var.get() or "Todo").strip()
                if f == "Mes":
                    if not (self.caja_mes_var.get() or "").strip():
                        self.caja_mes_var.set(datetime.now().strftime("%m"))
                    if not (self.caja_anio_var.get() or "").strip():
                        self.caja_anio_var.set(str(datetime.now().year))
                elif f == "Año":
                    if not (self.caja_anio_var.get() or "").strip():
                        self.caja_anio_var.set(str(datetime.now().year))
            except Exception:
                pass
            self._caja_refrescar()

        def _caja_filtro_limpiar():
            self.caja_filtro_var.set("Todo")
            self.caja_mes_var.set("")
            self.caja_anio_var.set(str(anio_actual))
            self.caja_desde_var.set("")
            self.caja_hasta_var.set("")
            self._caja_refrescar()

        tk.Button(filtros, text="Aplicar", command=_caja_filtro_aplicar).grid(row=0, column=6, sticky="w", padx=6, pady=4)
        tk.Button(filtros, text="Limpiar", command=_caja_filtro_limpiar).grid(row=0, column=7, sticky="w", padx=6, pady=4)

        combo_filtro.bind("<<ComboboxSelected>>", _caja_filtro_aplicar)
        combo_mes.bind("<<ComboboxSelected>>", _caja_filtro_aplicar)
        combo_anio.bind("<<ComboboxSelected>>", _caja_filtro_aplicar)
        ent_desde.bind("<Return>", _caja_filtro_aplicar)
        ent_hasta.bind("<Return>", _caja_filtro_aplicar)
        # Doble clic para abrir calendario
        ent_desde.bind("<Double-Button-1>", lambda e: self._open_date_picker(self.caja_desde_var))
        ent_hasta.bind("<Double-Button-1>", lambda e: self._open_date_picker(self.caja_hasta_var))

        # Al seleccionar fecha desde el calendario, aplicar automáticamente el filtro
        try:
            self.caja_desde_var.trace_add("write", lambda *_: _caja_filtro_aplicar())
            self.caja_hasta_var.trace_add("write", lambda *_: _caja_filtro_aplicar())
        except Exception:
            pass

        # Tabla movimientos
        cont = tk.Frame(frame)
        cont.pack(fill="both", expand=True, padx=10, pady=10)
        cont.grid_rowconfigure(0, weight=1)
        cont.grid_columnconfigure(0, weight=1)

        self.caja_tree = ttk.Treeview(cont, columns=("fecha","desc","debe","haber","saldo"), show="headings")
        cols = [
            ("fecha","FECHA",100),
            ("desc","DESCRIPCION",320),
            ("debe","DEBE",110),
            ("haber","HABER",110),
            ("saldo","SALDO",110),
        ]
        for col,title,w in cols:
            self.caja_tree.heading(col, text=title)
            self.caja_tree.column(col, width=w, anchor=("w" if col in ("fecha","desc") else "e"))

        vsb = ttk.Scrollbar(cont, orient="vertical", command=self.caja_tree.yview)
        hsb = ttk.Scrollbar(cont, orient="horizontal", command=self.caja_tree.xview)
        self.caja_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.caja_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # Scroll con rueda del mouse
        def _caja_on_mousewheel(event):
            try:
                # Windows
                self.caja_tree.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass

        self.caja_tree.bind("<MouseWheel>", _caja_on_mousewheel)
        self.caja_tree.bind("<Button-4>", lambda e: self.caja_tree.yview_scroll(-1, "units"))  # Linux
        self.caja_tree.bind("<Button-5>", lambda e: self.caja_tree.yview_scroll(1, "units"))   # Linux


        self._caja_refrescar()


def _caja_get_rango_fechas(self):
        """Devuelve (desde, hasta) como datetime.date según el buscador de fechas de Caja."""
        try:
            filtro = (self.caja_filtro_var.get() if hasattr(self, "caja_filtro_var") else "Todo").strip()
        except Exception:
            filtro = "Todo"

        hoy = datetime.now().date()
        desde = None
        hasta = None

        if filtro == "Mes":
            mes_s = (self.caja_mes_var.get() if hasattr(self, "caja_mes_var") else "").strip()
            anio_s = (self.caja_anio_var.get() if hasattr(self, "caja_anio_var") else "").strip()
            if mes_s:
                try:
                    mes = int(mes_s)
                except Exception:
                    mes = hoy.month
                try:
                    anio = int(anio_s) if anio_s else hoy.year
                except Exception:
                    anio = hoy.year
                try:
                    last = calendar.monthrange(anio, mes)[1]
                    desde = date(anio, mes, 1)
                    hasta = date(anio, mes, last)
                except Exception:
                    desde = None
                    hasta = None

        elif filtro == "Año":
            anio_s = (self.caja_anio_var.get() if hasattr(self, "caja_anio_var") else "").strip()
            if anio_s:
                try:
                    anio = int(anio_s)
                    desde = date(anio, 1, 1)
                    hasta = date(anio, 12, 31)
                except Exception:
                    desde = None
                    hasta = None

        elif filtro == "Rango":
            d1 = parse_fecha_ddmmyyyy(self.caja_desde_var.get() if hasattr(self, "caja_desde_var") else "")
            d2 = parse_fecha_ddmmyyyy(self.caja_hasta_var.get() if hasattr(self, "caja_hasta_var") else "")
            if d1:
                desde = d1.date()
            if d2:
                hasta = d2.date()

        return desde, hasta


def _caja_refrescar(self):
        if not hasattr(self, "caja_tree"):
            return
        self.caja_tree.delete(*self.caja_tree.get_children())

        movs = list(self.caja.get("movs", []) or [])

        def _mv_key(mv):
            d = parse_fecha_ddmmyyyy(str(mv.get("fecha", "")))
            dd = d.date() if d else date.min
            try:
                mid = int(mv.get("id", 0) or 0)
            except Exception:
                mid = 0
            return (dd, mid)

        # saldo acumulado real (en orden cronológico)
        movs_asc = sorted(movs, key=_mv_key)
        saldo = 0.0
        saldo_por_id = {}
        for mv in movs_asc:
            try:
                debe = float(mv.get("debe", 0.0) or 0.0)
            except Exception:
                debe = 0.0
            try:
                haber = float(mv.get("haber", 0.0) or 0.0)
            except Exception:
                haber = 0.0
            saldo += debe
            saldo -= haber
            try:
                saldo_por_id[int(mv.get("id", 0) or 0)] = saldo
            except Exception:
                pass

        # filtro por fechas (mes / rango / año)
        desde, hasta = self._caja_get_rango_fechas()

        def _pasa_filtro(mv):
            if not (desde or hasta):
                return True
            d = parse_fecha_ddmmyyyy(str(mv.get("fecha", "")))
            if not d:
                return True
            dd = d.date()
            if desde and dd < desde:
                return False
            if hasta and dd > hasta:
                return False
            return True

        # mostrar más nuevos → más viejos
        movs_desc = sorted(movs, key=_mv_key, reverse=True)
        for mv in movs_desc:
            if not _pasa_filtro(mv):
                continue
            try:
                mid = int(mv.get("id", 0) or 0)
            except Exception:
                mid = 0

            try:
                debe = float(mv.get("debe", 0.0) or 0.0)
            except Exception:
                debe = 0.0
            try:
                haber = float(mv.get("haber", 0.0) or 0.0)
            except Exception:
                haber = 0.0

            self.caja_tree.insert("", "end", iid=str(mid), values=(
                mv.get("fecha", ""),
                mv.get("descripcion", ""),
                fmt_money_es(debe) if debe else "",
                fmt_money_es(haber) if haber else "",
                fmt_money_es(float(saldo_por_id.get(mid, 0.0))),
            ))

        if hasattr(self, "caja_saldo_var"):
            self.caja_saldo_var.set(fmt_money_es(saldo))


def _caja_agregar_manual(self):
        desc = (self.caja_desc_var.get() or "").strip()
        if not desc:
            messagebox.showwarning("Caja", "Ingresá una descripción.")
            return
        debe = safe_float(self.caja_debe_var.get() or "0")
        haber = safe_float(self.caja_haber_var.get() or "0")
        if debe <= 0 and haber <= 0:
            messagebox.showwarning("Caja", "Debe o Haber debe ser mayor a 0.")
            return
        try:
            svc_caja_agregar_manual(self, descripcion=desc, debe=debe if debe > 0 else 0.0, haber=haber if haber > 0 else 0.0, fecha=hoy_str())
        except Exception as e:
            messagebox.showerror("Caja", f"No se pudo guardar el movimiento:\n{e}")
            return
        self.caja_desc_var.set("")
        self.caja_debe_var.set("")
        self.caja_haber_var.set("")
        self._caja_refrescar()

def _caja_borrar_mov(self):
        if not hasattr(self, "caja_tree"):
            return
        sel = self.caja_tree.selection()
        if not sel:
            messagebox.showinfo("Caja", "Seleccioná un movimiento.")
            return
        mid = int(sel[0])
        if not messagebox.askyesno("Caja", "¿Eliminar este movimiento?"):
            return
        try:
            svc_caja_borrar_mov(self, mov_id=mid)
        except Exception as e:
            messagebox.showerror("Caja", f"No se pudo eliminar el movimiento:\n{e}")
            return
        self._caja_refrescar()

def _caja_imprimir(self):
        try:
            from gv_core_shared_files import build_shared_document_folder

            shared_folder = build_shared_document_folder(
                self,
                kind='pdf',
                tipo='CAJA',
                entidad='',
                fecha=hoy_str(),
                usar_entidad=False,
                usar_fecha=True,
            )
            target_root = shared_folder or CARPETA_CAJA
            os.makedirs(target_root, exist_ok=True)
            nombre = f"CAJA_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
            pdf_path = os.path.join(target_root, nombre)

            desde, hasta = self._caja_get_rango_fechas()
            movs = list(self.caja.get("movs", []) or [])

            def _mv_key(mv):
                d = parse_fecha_ddmmyyyy(str(mv.get("fecha", "")))
                dd = d.date() if d else date.min
                try:
                    mid = int(mv.get("id", 0) or 0)
                except Exception:
                    mid = 0
                return (dd, mid)

            # saldo acumulado real (cronológico)
            movs_asc = sorted(movs, key=_mv_key)
            saldo = 0.0
            saldo_por_id = {}
            for mv in movs_asc:
                try:
                    debe = float(mv.get("debe", 0.0) or 0.0)
                except Exception:
                    debe = 0.0
                try:
                    haber = float(mv.get("haber", 0.0) or 0.0)
                except Exception:
                    haber = 0.0
                saldo += debe
                saldo -= haber
                try:
                    saldo_por_id[int(mv.get("id", 0) or 0)] = saldo
                except Exception:
                    pass

            def _pasa_filtro(mv):
                if not (desde or hasta):
                    return True
                d = parse_fecha_ddmmyyyy(str(mv.get("fecha", "")))
                if not d:
                    return True
                dd = d.date()
                if desde and dd < desde:
                    return False
                if hasta and dd > hasta:
                    return False
                return True

            rows = []
            movs_desc = sorted(movs, key=_mv_key, reverse=True)
            for mv in movs_desc:
                if not _pasa_filtro(mv):
                    continue
                try:
                    mid = int(mv.get("id", 0) or 0)
                except Exception:
                    mid = 0

                try:
                    debe = float(mv.get("debe", 0.0) or 0.0)
                except Exception:
                    debe = 0.0
                try:
                    haber = float(mv.get("haber", 0.0) or 0.0)
                except Exception:
                    haber = 0.0

                rows.append([
                    str(mv.get("fecha", "") or ""),
                    str(mv.get("descripcion", "") or ""),
                    f"$ {fmt_money_es(debe)}" if debe else "",
                    f"$ {fmt_money_es(haber)}" if haber else "",
                    f"$ {fmt_money_es(float(saldo_por_id.get(mid, 0.0)))}",
                ])

            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.pagesizes import A4
            from reportlab.lib import colors
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from xml.sax.saxutils import escape as _caja_escape

            styles = getSampleStyleSheet()
            celda_caja = ParagraphStyle("caja_celda", parent=styles["Normal"], fontSize=8.5, leading=10)
            doc = SimpleDocTemplate(pdf_path, pagesize=A4, leftMargin=18, rightMargin=18, topMargin=18, bottomMargin=18)
            story = []
            story.append(Paragraph("<b>Planilla de Caja</b>", styles["Title"]))
            story.append(Spacer(1, 8))

            # Envuelto en Paragraph para que una descripción larga pase a una
            # segunda línea en vez de salirse de la columna.
            data = [["Fecha", "Descripción", "Debe", "Haber", "Saldo"]] + [
                [Paragraph(_caja_escape(fila[0]), celda_caja), Paragraph(_caja_escape(fila[1]), celda_caja), fila[2], fila[3], fila[4]]
                for fila in rows
            ]
            t = Table(data, colWidths=[70, 260, 70, 70, 70], repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
            ]))
            story.append(t)
            doc.build(story)

            try:
                from gv_core_shared_files import register_generated_file
                register_generated_file(
                    self,
                    file_path=pdf_path,
                    kind='pdf',
                    tipo_documento='PLANILLA DE CAJA',
                    tipo_carpeta='CAJA',
                    coleccion_origen='caja',
                    entidad='',
                    entidad_tipo='caja',
                    fecha_documento=hoy_str(),
                    numero_documento='',
                    usar_entidad=False,
                    usar_fecha=True,
                    metadata_extra={'rows': len(rows or []), 'desde': str(desde or ''), 'hasta': str(hasta or '')},
                )
            except Exception:
                pass

            self._print_dialog(pdf_path)
        except Exception as e:
            messagebox.showerror("Caja", f"No se pudo imprimir:\n{e}")


def _save_compras(self):
        if hasattr(self, '_repo_save_compras'):
            self._repo_save_compras(self.compras)
        else:
            save_json(ARCHIVO_COMPRAS, self.compras)
        self._sync_compras_excel()


def _sync_compras_excel(self):
        try:
            os.makedirs(CARPETA_COMPRAS, exist_ok=True)
            headers = ["FECHA","PEDIDO","PROVEEDOR","CODIGO","DESCRIPCION","CANTIDAD","COSTO_UNITARIO","COSTO_TOTAL","OBS","ESTADO"]
            if not os.path.exists(ARCHIVO_DB_COMPRAS):
                wb = Workbook()
                ws = wb.active
                ws.title = "COMPRAS"
                ws.append(headers)
                wb.save(ARCHIVO_DB_COMPRAS)

            wb = load_workbook(ARCHIVO_DB_COMPRAS)
            ws = wb.active
            for idx, header in enumerate(headers, start=1):
                ws.cell(row=1, column=idx, value=header)
            # limpiar y reescribir (simple y seguro)
            if ws.max_row >= 2:
                ws.delete_rows(2, ws.max_row - 1)
            for it in self.compras.get("items", []):
                ws.append([
                    it.get("fecha",""),
                    it.get("pedido",""),
                    it.get("proveedor",""),
                    it.get("codigo",""),
                    it.get("descripcion",""),
                    it.get("cantidad",""),
                    it.get("costo_unitario",""),
                    it.get("costo_total",""),
                    it.get("obs",""),
                    it.get("estado","PENDIENTE"),
                ])
            wb.save(ARCHIVO_DB_COMPRAS)
        except Exception:
            pass


def _compras_add(self, *, proveedor: str, codigo: str, descripcion: str, cantidad: float, obs: str = "", fecha: str | None = None, costo_unitario: float = 0.0):
        svc_compra_agregar(
            self,
            proveedor=proveedor,
            codigo=codigo,
            descripcion=descripcion,
            cantidad=float(cantidad or 0.0),
            obs=obs,
            fecha=fecha,
            costo_unitario=float(costo_unitario or 0.0),
        )


def _compras_refrescar(self):
        if not hasattr(self, "compras_tree"):
            return
        self.compras_tree.delete(*self.compras_tree.get_children())
        filtro = (self.compras_filtro_prov.get() or "").strip()
        filtro_low = filtro.lower()
        for it in self.compras.get("items", []):
            if filtro and filtro != "Todos" and str(it.get("proveedor","")).lower() != filtro_low:
                continue
            self.compras_tree.insert("", "end", iid=str(it.get("id")), values=(
                it.get("fecha",""),
                it.get("pedido",""),
                it.get("proveedor",""),
                it.get("codigo",""),
                it.get("descripcion",""),
                it.get("cantidad",""),
                fmt_money_es(float(it.get("costo_unitario", 0) or 0)),
                fmt_money_es(float(it.get("costo_total", 0) or 0)),
                it.get("obs",""),
                it.get("estado","PENDIENTE"),
            ))


def _compras_borrar(self):
        sel = self.compras_tree.selection() if hasattr(self, "compras_tree") else []
        if not sel:
            return
        cid = int(sel[0])
        try:
            svc_compra_eliminar(self, compra_id=cid)
        except ValueError as exc:
            messagebox.showinfo("Compras", str(exc))
        except Exception as exc:
            messagebox.showerror("Compras", f"No se pudo eliminar la compra:\n{exc}")


def _compras_generar_pedido_pdf(self):
        prov = (self.compras_filtro_prov.get() or "Todos").strip()
        try:
            result = svc_compra_generar_pedido_pdf(self, proveedor=prov)
        except ValueError as exc:
            messagebox.showinfo("Compras", str(exc))
            return
        except Exception as exc:
            messagebox.showerror("Compras", f"No se pudo generar el pedido PDF:\n{exc}")
            return
        messagebox.showinfo("Compras", "Pedido PDF generado:\n\n" + str(result.get("ruta", "")))


def _compras_marcar_comprado(self):
        sel = self.compras_tree.selection() if hasattr(self, "compras_tree") else []
        if not sel:
            return
        cid = int(sel[0])
        try:
            con_iva = messagebox.askyesnocancel(
                "Compras",
                "¿La compra fue con IVA?\n\n"
                "Sí: el estado de cuenta del proveedor se cargará con el total + IVA.\n"
                "No: el estado de cuenta del proveedor quedará con el precio base sin IVA.\n"
                "Cancelar: no marcar como comprado."
            )
            if con_iva is None:
                return
            iva_pct = 0.0
            if con_iva:
                iva_in = askstring_modal(
                    "Compras",
                    "Alícuota de IVA para cargar al estado de cuenta del proveedor:\n\n"
                    "Ejemplos: 21 / 10,5 / 27",
                    parent=self,
                    initialvalue="21",
                    width=28,
                )
                if iva_in is None:
                    return
                iva_pct = safe_float(iva_in or "21")
                if iva_pct < 0:
                    messagebox.showinfo("Compras", "La alícuota de IVA no puede ser negativa.")
                    return
            result = svc_compra_marcar_comprado(self, compra_id=cid, compra_con_iva=bool(con_iva), iva_pct=iva_pct)
            warnings = list(result.get("warnings") or [])
            if warnings:
                messagebox.showwarning("Compras", "Compra marcada como comprada, pero hubo avisos:\n\n" + "\n".join(warnings[:10]))

        except ValueError as exc:
            messagebox.showinfo("Compras", str(exc))
        except Exception as exc:
            messagebox.showerror("Compras", f"No se pudo marcar la compra como comprada:\n{exc}")

def _cheques_pedir_fecha_estado(self, titulo='Fecha del cambio de estado'):
    """Solicita fecha efectiva con entrada manual y calendario estándar de VARITAMBO."""
    win = tk.Toplevel(self)
    win.title(titulo)
    win.transient(self)
    win.resizable(False, False)
    win.grab_set()
    var = tk.StringVar(value=hoy_str())
    resultado = {'fecha': None}
    body = tk.Frame(win, padx=14, pady=12)
    body.pack(fill='both', expand=True)
    tk.Label(body, text='Fecha del cambio:').grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 5))
    entry = tk.Entry(body, textvariable=var, width=16, justify='center')
    entry.grid(row=1, column=0, sticky='w')
    tk.Button(body, text='📅', width=4, command=lambda: self._open_date_picker(var)).grid(row=1, column=1, padx=(6, 0))
    tk.Label(body, text='Formato: DD/MM/AAAA', fg='#666666').grid(row=2, column=0, columnspan=2, sticky='w', pady=(4, 0))
    botones = tk.Frame(body)
    botones.grid(row=3, column=0, columnspan=2, sticky='e', pady=(12, 0))
    def aceptar():
        texto = (var.get() or '').strip()
        try:
            datetime.strptime(texto, '%d/%m/%Y')
        except Exception:
            messagebox.showwarning('Fecha inválida', 'Ingresá una fecha válida con formato DD/MM/AAAA.', parent=win)
            entry.focus_set()
            return
        resultado['fecha'] = texto
        win.destroy()
    tk.Button(botones, text='Cancelar', command=win.destroy).pack(side='right', padx=(6, 0))
    tk.Button(botones, text='Aplicar', command=aceptar).pack(side='right')
    entry.focus_set()
    entry.selection_range(0, 'end')
    self.update_idletasks()
    win.update_idletasks()
    x = self.winfo_rootx() + max(0, (self.winfo_width()-win.winfo_reqwidth())//2)
    y = self.winfo_rooty() + max(0, (self.winfo_height()-win.winfo_reqheight())//2)
    win.geometry(f'+{x}+{y}')
    self.wait_window(win)
    return resultado['fecha']

def _cheques_aplicar_estado(self):
        sel = self.chk_tree.selection() if hasattr(self, 'chk_tree') else []
        if not sel:
            messagebox.showinfo('Cheques', 'Seleccioná un cheque.')
            return
        iid = str(sel[0] or '').strip()
        cheque_uid = _normalize_cheque_uid(iid) if iid.upper().startswith('CHT-') else ''
        rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid))
        if rownum <= 0:
            messagebox.showwarning('Cheques', 'No se pudo identificar el cheque.')
            return

        estado = (self.chk_estado_var.get() if hasattr(self, 'chk_estado_var') else 'PENDIENTE').strip().upper()
        if estado not in ('PENDIENTE', 'COBRADO', 'RECHAZADO', 'CEDIDO A'):
            estado = 'PENDIENTE'

        fecha_estado = _cheques_pedir_fecha_estado(self)
        if not fecha_estado:
            return
        cedido_a = ''
        fecha_cedido = ''
        cuit_prov = ''
        if estado == 'CEDIDO A':
            current = {}
            try:
                current = self._leer_excel_row_dict(ARCHIVO_DB_CHEQUES, rownum)
            except Exception:
                current = {}
            dialog = self._cheque_dialog_cedido_a(
                initial_name=str(current.get('PROVEEDOR', '') or ''),
                initial_cuit=str(current.get('CUIT PROVEEDOR', '') or ''),
            )
            if dialog is None:
                return
            cedido_a = str(dialog.get('cedido_a', '') or '').strip()
            cuit_prov = solo_digitos(str(dialog.get('cuit_prov', '') or ''))
            fecha_cedido = hoy_str()

        try:
            svc_cheque_aplicar_estado(self, rownum=rownum, cheque_uid=cheque_uid, estado=estado, cedido_a=cedido_a, fecha_cedido=fecha_cedido, cuit_prov=cuit_prov, fecha_estado=fecha_estado)
        except ValueError as exc:
            messagebox.showwarning('Cheques', str(exc))
        except Exception as exc:
            messagebox.showerror('Cheques', f'No se pudo actualizar CHEQUES.xlsx:\n{exc}')


def _cheques_modificar(self):
        sel = self.chk_tree.selection() if hasattr(self, 'chk_tree') else []
        if not sel:
            messagebox.showinfo('Cheques', 'Seleccioná un cheque.')
            return
        iid_sel = str(sel[0] or '').strip()
        cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHT-') else ''
        rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
        if rownum <= 0:
            messagebox.showwarning('Cheques', 'No se pudo identificar el cheque.')
            return

        vals = self.chk_tree.item(sel[0], 'values')
        if not vals:
            return

        row_data = {}
        try:
            row_data = self._leer_excel_row_dict(ARCHIVO_DB_CHEQUES, rownum)
        except Exception:
            row_data = {}

        dlg = tk.Toplevel(self)
        dlg.title('Modificar cheque (terceros)')
        dlg.resizable(False, False)

        fent = tk.StringVar(value=str(vals[0]))
        tipo = tk.StringVar(value=str(vals[1]))
        num = tk.StringVar(value=str(vals[2]))
        banco = tk.StringVar(value=str(vals[3]))
        fem = tk.StringVar(value=str(vals[4]))
        fvto = tk.StringVar(value=str(vals[5]))
        monto = tk.StringVar(value=str(vals[6]).replace('.', '').replace(',', '.'))
        cliente = tk.StringVar(value=str(vals[7]))
        cuit = tk.StringVar(value=str(vals[8]))
        cedido = tk.StringVar(value=str(vals[9]))
        fced = tk.StringVar(value=str(vals[10]))
        estado = tk.StringVar(value=str(vals[11]))
        cuit_prov = tk.StringVar(value=solo_digitos(str(row_data.get('CUIT PROVEEDOR', '') or '')))

        proveedores = sorted(list(getattr(self, 'proveedores', []) or []), key=lambda p: str(p.get('nombre', '')).lower())
        provider_map = {}
        provider_values = ['']
        selected_provider = tk.StringVar(value='')
        for p in proveedores:
            nombre = str(p.get('nombre', '')).strip()
            cuit_p = str(p.get('cuit', '')).strip()
            label = f'{nombre} | {cuit_p}' if cuit_p else nombre
            provider_map[label] = p
            provider_values.append(label)
            if solo_digitos(cuit_p) == solo_digitos(cuit_prov.get()) or (not cuit_prov.get() and nombre.strip().lower() == str(cedido.get()).strip().lower()):
                selected_provider.set(label)

        def row(lbl, var, r, cal=False, w=34):
            tk.Label(dlg, text=lbl).grid(row=r, column=0, sticky='w', padx=8, pady=4)
            ent = tk.Entry(dlg, textvariable=var, width=w)
            ent.grid(row=r, column=1, padx=8, pady=4, sticky='w')
            if cal:
                tk.Button(dlg, text='📅', command=lambda: self._open_date_picker(var)).grid(row=r, column=2, padx=4)
                ent.bind('<Double-1>', lambda _e: self._open_date_picker(var))

        def on_provider_selected(_evt=None):
            prov = provider_map.get(selected_provider.get())
            if prov:
                cedido.set(str(prov.get('nombre', '')).strip())
                cuit_prov.set(solo_digitos(str(prov.get('cuit', ''))))
            else:
                cuit_prov.set('')

        def on_manual_change(*_args):
            txt = str(cedido.get() or '').strip().lower()
            if not txt:
                selected_provider.set('')
                cuit_prov.set('')
                return
            for label, prov in provider_map.items():
                if str(prov.get('nombre', '')).strip().lower() == txt:
                    selected_provider.set(label)
                    cuit_prov.set(solo_digitos(str(prov.get('cuit', ''))))
                    return
            selected_provider.set('')
            cuit_prov.set('')

        row('Fecha entregado', fent, 0, cal=True)
        tk.Label(dlg, text='Tipo').grid(row=1, column=0, sticky='w', padx=8, pady=4)
        tk.Entry(dlg, textvariable=tipo, width=34, state='readonly').grid(row=1, column=1, padx=8, pady=4, sticky='w')
        row('Número', num, 2)
        row('Banco', banco, 3)
        row('Fecha emisión', fem, 4, cal=True)
        row('Fecha vencimiento', fvto, 5, cal=True)
        row('Monto', monto, 6)
        row('Cliente', cliente, 7)
        row('CUIT', cuit, 8)
        row('Cedido a', cedido, 9)
        tk.Label(dlg, text='Proveedor cargado').grid(row=10, column=0, sticky='w', padx=8, pady=4)
        combo = ttk.Combobox(dlg, textvariable=selected_provider, values=provider_values, width=30, state='readonly')
        combo.grid(row=10, column=1, padx=8, pady=4, sticky='w')
        combo.bind('<<ComboboxSelected>>', on_provider_selected)
        cedido.trace_add('write', on_manual_change)
        row('Fecha cedido', fced, 11, cal=True)

        tk.Label(dlg, text='Estado').grid(row=12, column=0, sticky='w', padx=8, pady=4)
        ttk.Combobox(dlg, textvariable=estado, values=['PENDIENTE', 'COBRADO', 'RECHAZADO', 'CEDIDO A'], width=30, state='readonly').grid(row=12, column=1, padx=8, pady=4, sticky='w')
        tk.Label(dlg, text='Al elegir un proveedor cargado, el cheque impacta como pago al proveedor.').grid(row=13, column=0, columnspan=3, sticky='w', padx=8, pady=(2, 6))

        def guardar():
            estado_val = (estado.get().strip().upper() or 'PENDIENTE')
            prov_nombre = cedido.get().strip()
            prov_cuit_val = solo_digitos(cuit_prov.get())
            if estado_val == 'CEDIDO A' and not prov_nombre:
                messagebox.showwarning('Cheques', 'Tenés que ingresar a quién fue cedido el cheque.', parent=dlg)
                return
            updates = {
                'FECHA ENTREGADO': fent.get().strip(),
                'TIPO': (tipo.get().strip().upper() or 'CHEQUE'),
                'NUMERO CHEQUE': num.get().strip(),
                'BANCO': banco.get().strip(),
                'FECHA EMISION': fem.get().strip(),
                'FECHA VENCIMIENTO': fvto.get().strip(),
                'MONTO': monto.get().strip(),
                'CLIENTE': cliente.get().strip(),
                'CUIT': cuit.get().strip(),
                'PROVEEDOR': prov_nombre if estado_val == 'CEDIDO A' else '',
                'CUIT PROVEEDOR': prov_cuit_val if estado_val == 'CEDIDO A' else '',
                'FECHA CEDIDO': fced.get().strip() if estado_val == 'CEDIDO A' else '',
                'ESTADO': estado_val,
            }
            try:
                svc_cheque_modificar(self, rownum=rownum, cheque_uid=cheque_uid, updates=updates)
            except ValueError as exc:
                messagebox.showwarning('Cheques', str(exc), parent=dlg)
                return
            except Exception as exc:
                messagebox.showerror('Cheques', f'No se pudo guardar:\n{exc}', parent=dlg)
                return
            dlg.destroy()

        tk.Button(dlg, text='Guardar', command=guardar).grid(row=14, column=1, sticky='e', padx=8, pady=10)
        tk.Button(dlg, text='Cancelar', command=dlg.destroy).grid(row=14, column=2, padx=8, pady=10)


def _cheques_borrar(self):
        sel = self.chk_tree.selection() if hasattr(self, 'chk_tree') else []
        if not sel:
            messagebox.showinfo('Cheques', 'Seleccioná un cheque.')
            return
        iid_sel = str(sel[0] or '').strip()
        cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHT-') else ''
        rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
        if rownum <= 0:
            messagebox.showwarning('Cheques', 'No se pudo identificar el cheque.')
            return

        if not messagebox.askyesno('Borrar cheque', '¿Borrar este cheque definitivamente del Excel?\n\nSi este cheque se usó como pago, se revertirá el saldo correspondiente.'):
            return
        try:
            svc_cheque_borrar(self, rownum=rownum, cheque_uid=cheque_uid)
        except ValueError as exc:
            messagebox.showwarning('Cheques', str(exc))
        except Exception as exc:
            messagebox.showerror('Cheques', f'No se pudo borrar:\n{exc}')


def _cp_aplicar_estado(self):
        if not hasattr(self, 'cp_tree'):
            return
        sel = self.cp_tree.selection()
        if not sel:
            messagebox.showinfo('Cheques propios', 'Seleccioná uno o más cheques propios.')
            return

        estado = (self.cp_estado_var.get() if hasattr(self, 'cp_estado_var') else 'PAGADO').strip().upper()
        if estado not in ('ENTREGADO', 'USADO', 'PAGADO', 'RECHAZADO'):
            estado = 'ENTREGADO'

        if len(sel) > 1 and not messagebox.askyesno('Cheques propios', f'¿Aplicar estado {estado} a {len(sel)} cheques seleccionados?'):
            return
        fecha_estado = _cheques_pedir_fecha_estado(self, 'Fecha del cambio de estado · Cheques propios')
        if not fecha_estado:
            return

        try:
            cheque_uids = [str(i or '').strip() for i in sel if str(i or '').strip().upper().startswith('CHP-')]
            rownums = [int(i) for i in sel if not str(i or '').strip().upper().startswith('CHP-')]
            svc_cheque_propio_aplicar_estado(self, rownums=rownums, cheque_uids=cheque_uids, estado=estado, fecha_estado=fecha_estado)
        except ValueError as exc:
            messagebox.showwarning('Cheques propios', str(exc))
        except Exception as exc:
            messagebox.showerror('Cheques propios', f'No se pudo actualizar la planilla:\n{exc}')


def _cp_agregar_cheque_propio(self):
        tipo = (self.cp_tipo_var.get() or 'Cheque').strip()
        fdado = (self.cp_fecha_dado.get() or '').strip()
        fvto = (self.cp_fecha_vto.get() or '').strip()
        num = (self.cp_num_var.get() or '').strip()
        monto_txt = (self.cp_monto_var.get() or '').strip()
        if not num:
            messagebox.showwarning('Cheques propios', 'Ingresá el número.')
            return
        monto = safe_float(monto_txt)
        if monto <= 0:
            messagebox.showwarning('Cheques propios', 'El monto debe ser mayor a 0.')
            return

        dest_tipo = (self.cp_dest_tipo.get() or 'PROVEEDOR').strip().upper()
        dest = ''
        cuit_prov = ''
        if dest_tipo == 'PROVEEDOR':
            dest = (self.cp_dest_prov.get() or '').strip()
            if not dest:
                messagebox.showwarning('Cheques propios', 'Seleccioná un proveedor o elegí MANUAL.')
                return
            pr = next((p for p in self.proveedores if p.get('nombre', '') == dest), None)
            cuit_prov = (pr or {}).get('cuit', '')
        else:
            dest = (self.cp_dest_manual.get() or '').strip()
            if not dest:
                messagebox.showwarning('Cheques propios', 'Ingresá el destinatario manual.')
                return

        estado_cp = 'USADO' if dest_tipo == 'PROVEEDOR' else 'ENTREGADO'
        row = {
            'TIPO': tipo,
            'FECHA DADO': fdado,
            'FECHA VTO': fvto,
            'NUMERO': num,
            'MONTO': float(monto),
            'DESTINATARIO': dest,
            'DESTINATARIO_TIPO': dest_tipo,
            'CUIT PROV': cuit_prov,
            'ESTADO': estado_cp,
        }
        try:
            svc_cheque_propio_agregar(self, row=row)
        except Exception as exc:
            messagebox.showerror('Cheques propios', f'No se pudo agregar el cheque:\n{exc}')
            return
        self.cp_num_var.set('')
        self.cp_monto_var.set('')


def _cp_modificar(self):
        if not hasattr(self, 'cp_tree'):
            return
        sel = self.cp_tree.selection()
        if not sel:
            messagebox.showinfo('Cheques propios', 'Seleccioná un cheque propio.')
            return
        if len(sel) > 1:
            messagebox.showinfo('Cheques propios', 'Seleccioná un solo cheque para modificar.')
            return

        iid_sel = str(sel[0] or '').strip()
        cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHP-') else ''
        rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
        if rownum <= 0:
            messagebox.showwarning('Cheques propios', 'No se pudo identificar el cheque.')
            return

        try:
            original = self._leer_excel_row_dict(ARCHIVO_DB_CHEQUES_PROPIOS, rownum)
        except Exception as e:
            messagebox.showerror('Cheques propios', f'No se pudo leer el cheque:\n{e}')
            return

        dlg = tk.Toplevel(self)
        dlg.title('Modificar cheque propio')
        dlg.transient(self)
        dlg.grab_set()
        try:
            dlg.attributes('-topmost', True)
        except Exception:
            pass

        tipo_var = tk.StringVar(value=(original.get('TIPO', 'Cheque') or 'Cheque'))
        fdado_var = tk.StringVar(value=(original.get('FECHA DADO', '') or ''))
        fvto_var = tk.StringVar(value=(original.get('FECHA VTO', '') or ''))
        num_var = tk.StringVar(value=(original.get('NUMERO', '') or ''))
        monto_var = tk.StringVar(value=fmt_money_es(safe_float(original.get('MONTO', '0'))))
        dest_tipo_var = tk.StringVar(value=((original.get('DESTINATARIO_TIPO', 'MANUAL') or 'MANUAL').strip().upper()))
        dest_prov_var = tk.StringVar(value=(original.get('DESTINATARIO', '') or ''))
        dest_manual_var = tk.StringVar(value=(original.get('DESTINATARIO', '') or ''))
        estado_var = tk.StringVar(value=((original.get('ESTADO', 'ENTREGADO') or 'ENTREGADO').strip().upper()))

        frm = tk.Frame(dlg)
        frm.pack(fill='both', expand=True, padx=12, pady=10)

        labels = ['Tipo', 'Fecha dado', 'Fecha vto', 'N° cheque', 'Monto $', 'Destino', 'Proveedor', 'Manual', 'Estado']
        for i, lab in enumerate(labels):
            tk.Label(frm, text=lab).grid(row=i, column=0, sticky='w', padx=(0, 8), pady=3)

        ttk.Combobox(frm, textvariable=tipo_var, values=['Cheque', 'eCheq'], width=12, state='readonly').grid(row=0, column=1, sticky='w', pady=3)
        e1 = tk.Entry(frm, textvariable=fdado_var, width=14)
        e1.grid(row=1, column=1, sticky='w', pady=3)
        tk.Button(frm, text='📅', command=lambda: self._open_date_picker(fdado_var)).grid(row=1, column=2, sticky='w', padx=4)
        e2 = tk.Entry(frm, textvariable=fvto_var, width=14)
        e2.grid(row=2, column=1, sticky='w', pady=3)
        tk.Button(frm, text='📅', command=lambda: self._open_date_picker(fvto_var)).grid(row=2, column=2, sticky='w', padx=4)
        tk.Entry(frm, textvariable=num_var, width=18).grid(row=3, column=1, sticky='w', pady=3)
        monto_entry = tk.Entry(frm, textvariable=monto_var, width=18)
        monto_entry.grid(row=4, column=1, sticky='w', pady=3)
        monto_entry.bind('<FocusOut>', lambda _e: set_money_var(monto_var))
        ttk.Combobox(frm, textvariable=dest_tipo_var, values=['PROVEEDOR', 'MANUAL'], width=14, state='readonly').grid(row=5, column=1, sticky='w', pady=3)
        prov_combo = ttk.Combobox(frm, textvariable=dest_prov_var, values=self._nombres_proveedores(), width=32, state='readonly')
        prov_combo.grid(row=6, column=1, sticky='w', pady=3)
        ent_manual = tk.Entry(frm, textvariable=dest_manual_var, width=35)
        ent_manual.grid(row=7, column=1, sticky='w', pady=3)
        ttk.Combobox(frm, textvariable=estado_var, values=['ENTREGADO', 'USADO', 'PAGADO', 'RECHAZADO'], width=14, state='readonly').grid(row=8, column=1, sticky='w', pady=3)

        def sync_dest(*_args):
            es_prov = (dest_tipo_var.get() or '').strip().upper() == 'PROVEEDOR'
            try:
                if es_prov:
                    prov_combo.configure(state='readonly')
                    ent_manual.configure(state='disabled')
                else:
                    prov_combo.configure(state='disabled')
                    ent_manual.configure(state='normal')
            except Exception:
                pass

        dest_tipo_var.trace_add('write', sync_dest)
        sync_dest()

        result = {'ok': False}

        def guardar():
            tipo = (tipo_var.get() or 'Cheque').strip()
            fdado = (fdado_var.get() or '').strip()
            fvto = (fvto_var.get() or '').strip()
            num = (num_var.get() or '').strip()
            monto = safe_float(monto_var.get())
            dest_tipo = (dest_tipo_var.get() or 'MANUAL').strip().upper()
            estado = (estado_var.get() or 'ENTREGADO').strip().upper()
            if not num:
                messagebox.showwarning('Cheques propios', 'Ingresá el número.', parent=dlg)
                return
            if monto <= 0:
                messagebox.showwarning('Cheques propios', 'El monto debe ser mayor a 0.', parent=dlg)
                return

            dest = ''
            cuit_prov = ''
            if dest_tipo == 'PROVEEDOR':
                dest = (dest_prov_var.get() or '').strip()
                if not dest:
                    messagebox.showwarning('Cheques propios', 'Seleccioná un proveedor.', parent=dlg)
                    return
                pr = next((p for p in self.proveedores if p.get('nombre', '') == dest), None)
                cuit_prov = (pr or {}).get('cuit', '')
                if estado == 'ENTREGADO':
                    estado = 'USADO'
            else:
                dest = (dest_manual_var.get() or '').strip()
                if not dest:
                    messagebox.showwarning('Cheques propios', 'Ingresá el destinatario manual.', parent=dlg)
                    return
                if estado == 'USADO':
                    estado = 'ENTREGADO'

            updates = {
                'TIPO': tipo,
                'FECHA DADO': fdado,
                'FECHA VTO': fvto,
                'NUMERO': num,
                'MONTO': float(monto),
                'DESTINATARIO': dest,
                'DESTINATARIO_TIPO': dest_tipo,
                'CUIT PROV': cuit_prov,
                'ESTADO': estado,
            }
            try:
                svc_cheque_propio_modificar(self, rownum=rownum, cheque_uid=cheque_uid, updates=updates)
            except Exception as exc:
                messagebox.showerror('Cheques propios', f'No se pudo actualizar el cheque:\n{exc}', parent=dlg)
                return
            result['ok'] = True
            dlg.destroy()

        btns = tk.Frame(dlg)
        btns.pack(fill='x', padx=12, pady=(0, 10))
        tk.Button(btns, text='Guardar cambios', command=guardar).pack(side='left')
        tk.Button(btns, text='Cancelar', command=dlg.destroy).pack(side='left', padx=6)

        dlg.wait_window()
        if result['ok']:
            try:
                self._cp_refrescar()
            except Exception:
                pass


def _cp_borrar(self):
        if not hasattr(self, 'cp_tree'):
            return
        sel = self.cp_tree.selection()
        if not sel:
            messagebox.showinfo('Cheques propios', 'Seleccioná un cheque propio.')
            return
        iid_sel = str(sel[0] or '').strip()
        cheque_uid = _normalize_cheque_uid(iid_sel) if iid_sel.upper().startswith('CHP-') else ''
        rownum = resolve_cheque_rownum_by_uid(ARCHIVO_DB_CHEQUES_PROPIOS, cheque_uid=cheque_uid, rownum=(0 if cheque_uid else iid_sel))
        if rownum <= 0:
            messagebox.showwarning('Cheques propios', 'No se pudo identificar el cheque.')
            return
        if not messagebox.askyesno('Borrar', '¿Borrar este cheque propio del Excel?\n\nSi este cheque fue usado como pago a un proveedor, se revertirá el saldo.'):
            return
        try:
            svc_cheque_propio_borrar(self, rownum=rownum, cheque_uid=cheque_uid)
        except ValueError as exc:
            messagebox.showwarning('Cheques propios', str(exc))
        except Exception as exc:
            messagebox.showerror('Cheques propios', f'No se pudo borrar: {exc}')


def bind_operaciones_methods(cls):
    cls._save_proveedores = _save_proveedores
    cls._sync_proveedores_excel = _sync_proveedores_excel
    cls._cheque_set_estado_row = _cheque_set_estado_row
    cls._cheque_dialog_cedido_a = _cheque_dialog_cedido_a
    cls._crear_tab_proveedores = _crear_tab_proveedores
    cls._prov_refrescar_lista = _prov_refrescar_lista
    cls._prov_on_select = _prov_on_select
    cls._prov_det_obj = _prov_det_obj
    cls._prov_calcular_saldo = _prov_calcular_saldo
    cls._prov_refrescar_detalle = _prov_refrescar_detalle
    cls._prov_limpiar_form = _prov_limpiar_form
    cls._prov_agregar = _prov_agregar
    cls._prov_modificar = _prov_modificar
    cls._prov_eliminar = _prov_eliminar
    cls._prov_doc_adjuntar_pdf = _prov_doc_adjuntar_pdf
    cls._prov_doc_agregar = _prov_doc_agregar
    cls._prov_doc_eliminar = _prov_doc_eliminar
    cls._prov_pago_agregar = _prov_pago_agregar
    cls._prov_pago_eliminar = _prov_pago_eliminar
    cls._prov_pago_usar_cheque = _prov_pago_usar_cheque
    cls._prov_pago_usar_cheque_propio = _prov_pago_usar_cheque_propio
    cls._cheques_aplicar_estado = _cheques_aplicar_estado
    cls._cheques_modificar = _cheques_modificar
    cls._cheques_borrar = _cheques_borrar
    cls._cp_aplicar_estado = _cp_aplicar_estado
    cls._cp_agregar_cheque_propio = _cp_agregar_cheque_propio
    cls._cp_modificar = _cp_modificar
    cls._cp_borrar = _cp_borrar
    cls._exportar_datos = _exportar_datos
    cls._importar_datos = _importar_datos
    cls._init_caja_excel = _init_caja_excel
    cls._sync_caja_excel = _sync_caja_excel
    cls._save_caja = _save_caja
    cls._caja_calc_saldo = _caja_calc_saldo
    cls._caja_add_mov = _caja_add_mov
    cls._caja_remove_mov = _caja_remove_mov
    cls._crear_tab_compras = _crear_tab_compras
    cls._crear_tab_caja = _crear_tab_caja
    cls._caja_get_rango_fechas = _caja_get_rango_fechas
    cls._caja_refrescar = _caja_refrescar
    cls._caja_agregar_manual = _caja_agregar_manual
    cls._caja_borrar_mov = _caja_borrar_mov
    cls._caja_imprimir = _caja_imprimir
    cls._save_compras = _save_compras
    cls._sync_compras_excel = _sync_compras_excel
    cls._compras_add = _compras_add
    cls._compras_refrescar = _compras_refrescar
    cls._compras_borrar = _compras_borrar
    cls._compras_generar_pedido_pdf = _compras_generar_pedido_pdf
    cls._compras_marcar_comprado = _compras_marcar_comprado
    cls._compras_rep_proveedores_vals = _compras_rep_proveedores_vals
    cls._compras_rep_rubros_vals = _compras_rep_rubros_vals
    cls._compras_rep_parse_filtros = _compras_rep_parse_filtros
    cls._compras_rep_limpiar_tree = _compras_rep_limpiar_tree
    cls._compras_rep_config_tree = _compras_rep_config_tree
    cls._compras_rep_render_proveedor = _compras_rep_render_proveedor
    cls._compras_rep_render_periodo = _compras_rep_render_periodo
    cls._compras_rep_render_rubro = _compras_rep_render_rubro
    cls._compras_rep_generar = _compras_rep_generar
    cls._compras_rep_export_excel = _compras_rep_export_excel
    cls._compras_ver_reportes = _compras_ver_reportes
    cls._caja_bancos_formas_vals = _caja_bancos_formas_vals
    cls._caja_bancos_parse_filtros = _caja_bancos_parse_filtros
    cls._caja_bancos_limpiar_tree = _caja_bancos_limpiar_tree
    cls._caja_bancos_config_tree = _caja_bancos_config_tree
    cls._caja_bancos_render_resumen = _caja_bancos_render_resumen
    cls._caja_bancos_render_periodo = _caja_bancos_render_periodo
    cls._caja_bancos_render_bancos_movs = _caja_bancos_render_bancos_movs
    cls._caja_bancos_render_bancos_contraparte = _caja_bancos_render_bancos_contraparte
    cls._caja_bancos_generar = _caja_bancos_generar
    cls._caja_bancos_export_excel = _caja_bancos_export_excel
    cls._caja_ver_reportes = _caja_ver_reportes
