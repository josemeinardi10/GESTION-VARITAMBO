# -*- coding: utf-8 -*-
from __future__ import annotations

import ast
import atexit
import functools
import json
import os
import re
import threading
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from gv_core_config import APP_DIR, BASE_DIR, CARPETA_LOGS

CARPETA_DIAGNOSTICO_TECNICO = os.path.join(BASE_DIR, 'DIAGNOSTICO_TECNICO')
CARPETA_DIAGNOSTICO_PROYECTO = os.path.join(APP_DIR, 'DIAGNOSTICO_TECNICO')
ARCHIVO_EVENTOS_JSONL = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'pro16_diagnostico_eventos.jsonl')
ARCHIVO_RESUMEN_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'pro16_diagnostico_resumen.json')
ARCHIVO_RESUMEN_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'pro16_diagnostico_resumen.txt')
ARCHIVO_MAPA_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_MAPA_INICIAL_SISTEMA.json')
ARCHIVO_MAPA_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_MAPA_INICIAL_SISTEMA.txt')
ARCHIVO_PUNTOS_PESADOS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_PUNTOS_PESADOS_INICIALES.txt')
ARCHIVO_SESION_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'pro16_sesion_diagnostico.json')
ARCHIVO_INSTALACION_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'LEEME_PRO16_DIAGNOSTICO.txt')
ARCHIVO_CARPETA_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'LEEME_CARPETA_DIAGNOSTICO.txt')

ARCHIVO_MODULOS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MAPA_MODULOS_SISTEMA.txt')
ARCHIVO_MODULOS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MAPA_MODULOS_SISTEMA.json')
ARCHIVO_INVENTARIO_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'INVENTARIO_FUNCIONAL_COMPLETO.txt')
ARCHIVO_INVENTARIO_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'INVENTARIO_FUNCIONAL_COMPLETO.json')
ARCHIVO_METODOS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'METODOS_GIGANTES_Y_CRITICOS.txt')
ARCHIVO_METODOS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'METODOS_GIGANTES_Y_CRITICOS.json')
ARCHIVO_ARRANQUE_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MAPA_DE_ARRANQUE_COMPLETO.txt')
ARCHIVO_ARRANQUE_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MAPA_DE_ARRANQUE_COMPLETO.json')
ARCHIVO_FLUJOS_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'FLUJOS_CRITICOS_DEL_SISTEMA.txt')
ARCHIVO_FLUJOS_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'FLUJOS_CRITICOS_DEL_SISTEMA.json')
ARCHIVO_DUPLICACIONES_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'DUPLICACIONES_Y_BLOQUES_REPETIDOS.txt')
ARCHIVO_DUPLICACIONES_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'DUPLICACIONES_Y_BLOQUES_REPETIDOS.json')
ARCHIVO_BLOQUEANTES_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'OPERACIONES_BLOQUEANTES_Y_CUELLOS_DE_BOTELLA.txt')
ARCHIVO_BLOQUEANTES_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'OPERACIONES_BLOQUEANTES_Y_CUELLOS_DE_BOTELLA.json')
ARCHIVO_RIESGO_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MATRIZ_DE_RIESGO_TECNICO.txt')
ARCHIVO_RIESGO_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'MATRIZ_DE_RIESGO_TECNICO.json')
ARCHIVO_PLAN_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PLAN_DE_ATAQUE_PRO16_DESDE_16B.txt')
ARCHIVO_PLAN_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PLAN_DE_ATAQUE_PRO16_DESDE_16B.json')

ARCHIVO_MEDICION_REAL_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_MEDICION_REAL_TIEMPOS_BASE.txt')
ARCHIVO_MEDICION_REAL_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_MEDICION_REAL_TIEMPOS_BASE.json')
ARCHIVO_BASELINE_ARRANQUE_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_LINEA_BASE_ARRANQUE.txt')
ARCHIVO_BASELINE_ARRANQUE_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_LINEA_BASE_ARRANQUE.json')
ARCHIVO_RANKING_RUNTIME_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_RANKING_TABS_Y_OPERACIONES.txt')
ARCHIVO_RANKING_RUNTIME_JSON = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_RANKING_TABS_Y_OPERACIONES.json')
ARCHIVO_ALERTAS_RUNTIME_TXT = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'PRO16_ALERTAS_RUNTIME.txt')
ARCHIVO_HISTORIAL_SESIONES_JSONL = os.path.join(CARPETA_DIAGNOSTICO_TECNICO, 'pro16_historial_sesiones.jsonl')


DOMAIN_DEFS = {
    'arranque': {
        'label': 'Arranque / inicialización',
        'tokens': ['_main', 'startup', 'splash', 'arranque', 'prelogin', 'login', 'init_', '__init__', 'sesion', 'despliegue'],
    },
    'tabs_ui': {
        'label': 'UI / tabs / render',
        'tokens': ['_crear_tab_', 'tab_', 'notebook', 'tree', 'render', 'refrescar', 'refresh', 'combo', 'listbox'],
    },
    'facturacion': {
        'label': 'Facturación / AFIP',
        'tokens': ['_fac', 'factura', 'afip', 'cae', 'wsfe', 'cbte', 'fiscal'],
    },
    'recibos_resumenes': {
        'label': 'Recibos / resúmenes / cuenta corriente',
        'tokens': ['_rec', '_res', 'recibo', 'resumen', 'saldo', 'ctacte', 'cuenta'],
    },
    'caja_cheques': {
        'label': 'Caja / bancos / cheques',
        'tokens': ['caja', 'cheque', 'banco', '_cp_'],
    },
    'proveedores_compras': {
        'label': 'Proveedores / compras',
        'tokens': ['prov', 'proveedor', 'compra', 'pedido'],
    },
    'presupuestos': {
        'label': 'Presupuestos / proforma',
        'tokens': ['pres', 'presupuesto', 'proforma', 'tabla_pro'],
    },
    'listas_productos': {
        'label': 'Listas / productos / stock / dólar',
        'tokens': ['lista', 'precio', 'producto', 'stock', 'bna', 'cotizacion', 'usd', 'dolar'],
    },
    'reportes_pdfs': {
        'label': 'Reportes / exportación / PDF',
        'tokens': ['pdf', 'reporte', 'report', 'export', 'import', 'excel', 'xlsx'],
    },
    'backend_seguridad': {
        'label': 'Backend / seguridad / sincronización',
        'tokens': ['backend', 'remote', 'sync', 'postgres', 'repo_', 'guardar', 'save_', 'load_', 'usuario', 'rol', 'seguridad'],
    },
}

CONCERN_PATTERNS = {
    'ui': ['tk.', 'ttk.', 'Treeview', 'Combobox', 'Notebook', 'Toplevel', 'Label', 'Button', 'Entry', 'messagebox.', '.after', '.wait_window', '.grab_set', '.mainloop'],
    'persistencia': ['open', 'json.', 'save', 'load', 'write', 'read', 'repo_', 'Path.', 'os.path', 'shutil.', 'wb.save', 'xlsx', 'csv'],
    'red': ['requests.', 'socket', 'urllib', 'http', 'wsfe', 'afip', 'remote', 'sync', 'bna'],
    'pdf': ['pdf', 'canvas', 'reportlab', 'SimpleDocTemplate', 'TableStyle'],
    'excel': ['Workbook', 'load_workbook', 'openpyxl', 'read_excel', 'to_excel', 'xlsx'],
    'mensajes': ['showinfo', 'showwarning', 'showerror', 'askyesno', 'dbg', 'print'],
}

BLOCKING_PATTERNS = {
    'red_o_webservice': ['requests.', 'urllib', 'socket', 'wsfe', 'afip', 'remote', 'sync', 'bna'],
    'disco_json_excel_pdf': ['open', 'write', 'read', 'json.', 'shutil.', 'wb.save', 'load_workbook', 'to_excel', 'read_excel', 'pdf', 'canvas', 'SimpleDocTemplate'],
    'esperas_o_modales': ['sleep', 'wait_window', 'wait_visibility', 'join', 'mainloop'],
    'subproceso_o_sistema': ['subprocess.', 'os.system', 'startfile', 'Popen'],
}

STARTUP_SEQUENCE = [
    '_ejecutar_main_si_corresponde',
    '_main',
    'GestorApp.__init__',
    '_pro12e_validar_despliegue_prelogin',
    '_pro12a_login_inicial',
    '_init_excel_databases',
    '_pro15b_enqueue_startup_task',
    '_pro15b_run_next_startup_task',
    '_pro15c_schedule_finish_check',
    '_pro15c_finish_splash',
]

FLOW_DEFS = [
    ('Facturación', ['_fac', 'factura', 'afip', 'cae', 'wsfe', 'cbte']),
    ('Recibos', ['_rec', 'recibo']),
    ('Resúmenes de cuenta', ['_res', 'resumen', 'ctacte', 'saldo']),
    ('Caja', ['caja', 'banco']),
    ('Cheques', ['cheque', '_cp_']),
    ('Proveedores', ['prov', 'proveedor']),
    ('Compras', ['compra', 'pedido']),
    ('Presupuestos / Proforma', ['pres', 'presupuesto', 'proforma', 'tabla_pro']),
    ('Listas de precios / Productos', ['lista', 'precio', 'producto', 'stock', 'bna', 'usd', 'dolar']),
    ('Reportes / exportaciones / PDF', ['reporte', 'report', 'export', 'import', 'pdf', 'excel']),
    ('Login / usuarios / permisos', ['login', 'usuario', 'rol', 'permiso', 'seguridad', 'sesion']),
    ('Backend / PostgreSQL / despliegue', ['backend', 'postgres', 'remote', 'sync', 'despliegue']),
]


RISK_ITEMS = [
    {
        'key': 'startup_monolith',
        'title': 'Arranque acoplado en GestorApp.__init__',
        'target_tokens': ['GestorApp.__init__'],
        'notes': 'Mezcla UI, carga de datos, creación de tabs, refrescos y tareas diferidas en un único punto de entrada.',
    },
    {
        'key': 'presupuesto_pdf_monolith',
        'title': 'Generación de PDF de presupuesto demasiado grande',
        'target_tokens': ['_gestor__pres_generar_pdf', '_draw_tabla_pro_pdf'],
        'notes': 'Zona muy extensa y sensible por mezcla de layout, paginación, cálculos y salida PDF.',
    },
    {
        'key': 'facturacion_cross_flow',
        'title': 'Facturación cruza UI, AFIP, PDF y guardado',
        'target_tokens': ['_fac_emitir_y_guardar', '_afip_emitir_cae_wsfev1', '_fac_pdf', '_fac_store'],
        'notes': 'Flujo crítico con múltiples responsabilidades encadenadas y alto riesgo de bloqueo/regresión.',
    },
    {
        'key': 'login_modal',
        'title': 'Login modal y seguridad con variantes superpuestas',
        'target_tokens': ['_pro12a_login_inicial', '_pro12d_login_inicial', '_pro12a_login_inicial_fix_v94d'],
        'notes': 'Hay varias versiones y lógica sensible repetida en acceso, auditoría y seguridad.',
    },
    {
        'key': 'repo_main_thread',
        'title': 'Persistencia en hilo principal',
        'target_tokens': ['_repo_load_collection', '_repo_save_collection', '_repo_save_many', 'svc_factura_guardar'],
        'notes': 'Lecturas/escrituras base cruzan operaciones críticas y pueden frenar la interfaz.',
    },
    {
        'key': 'recibos_resumenes',
        'title': 'Recibos y resúmenes con impacto cruzado',
        'target_tokens': ['_rec_guardar_y_pdf', '_res_generar_stmt', '_generar_pdf_resumen', '_generar_pdf_recibo'],
        'notes': 'Cambios de estado y saldos requieren consistencia fuerte entre varios módulos.',
    },
    {
        'key': 'backend_panels',
        'title': 'Paneles backend / despliegue demasiado grandes',
        'target_tokens': ['_pro05f_backend_panel_pro13a', '_pro05f_backend_panel_pro13b', '_pro13e_panel'],
        'notes': 'UI técnica extensa con riesgo de mezclar red, mensajes, guardado y chequeos remotos.',
    },
    {
        'key': 'export_pdf',
        'title': 'Exportaciones y PDF corren en rutas pesadas',
        'target_tokens': ['_exportar_datos', '_importar_datos', '_fac_rep_export_excel', '_compras_rep_export_excel'],
        'notes': 'I/O intensivo y trazabilidad parcial frente a fallos o cancelaciones.',
    },
]


ATTACK_PLAN = {
    '16B': {
        'objetivo': 'Cerrar línea base real con medición y ranking de tiempos sobre arranque, tabs y flujos críticos.',
        'acciones': [
            'Consolidar eventos del helper de diagnóstico y correr sesiones de medición comparables.',
            'Medir arranque completo, login, tabs principales, facturación, resúmenes, recibos, exportaciones y repo save_many.',
            'Cruzar tiempos reales con el mapa estático para elegir 10 a 20 zonas iniciales.',
        ],
    },
    '16C': {
        'objetivo': 'Aliviar arranque y bloqueo visible sin cambiar funcionalidad.',
        'acciones': [
            'Mover a diferido lo que no sea obligatorio en el primer render.',
            'Separar cargas iniciales pesadas de la construcción visual mínima.',
            'Reducir refrescos completos y priorizar inicialización parcial / lazy.',
        ],
    },
    '16D': {
        'objetivo': 'Partir métodos gigantes y separar responsabilidades.',
        'acciones': [
            'Extraer presupuestos PDF/editor, facturación crítica y paneles backend en servicios/helpers internos.',
            'Reducir mezcla UI + guardado + PDF + red en los métodos más grandes.',
            'Dejar contratos claros entre UI, servicios, persistencia y salida PDF.',
        ],
    },
    '16E': {
        'objetivo': 'Centralizar duplicaciones y endurecer consistencia transversal.',
        'acciones': [
            'Unificar validaciones, mensajes, guardados múltiples, refrescos y cálculos repetidos.',
            'Crear helpers reutilizables para cliente/proveedor, IVA/totales, apertura de archivos y sincronización cruzada.',
            'Cerrar puntos de regresión con pruebas dirigidas sobre los flujos sensibles.',
        ],
    },
    'posponer': {
        'objetivo': 'No tocar todavía lo que depende de una arquitectura nueva mayor.',
        'acciones': [
            'Evitar rediseño visual profundo mientras no baje el acoplamiento técnico.',
            'Evitar reescritura total de AFIP o editor profesional antes de partir responsabilidades.',
            'No cambiar reglas de negocio visibles hasta cerrar línea base y riesgo de regresión.',
        ],
    },
}


def _now_iso() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _safe_len(value: Any) -> int:
    try:
        return len(value)
    except Exception:
        return 0


def _safe_read_text(path: Path) -> str:
    for enc in ('utf-8', 'utf-8-sig', 'latin-1'):
        try:
            return path.read_text(encoding=enc)
        except Exception:
            continue
    return ''




def _mirror_path(path: str) -> str | None:
    try:
        base_norm = os.path.normpath(BASE_DIR)
        app_norm = os.path.normpath(APP_DIR)
        if base_norm == app_norm:
            return None
        path_norm = os.path.normpath(path)
        if path_norm == base_norm:
            return app_norm
        prefix = base_norm + os.sep
        if path_norm.startswith(prefix):
            suffix = path_norm[len(prefix):]
            return os.path.join(app_norm, suffix)
    except Exception:
        return None
    return None

def _write_text(path: str, text: str) -> None:
    targets = [path]
    mirror = _mirror_path(path)
    if mirror:
        targets.append(mirror)
    for target in targets:
        try:
            os.makedirs(os.path.dirname(target) or BASE_DIR, exist_ok=True)
            with open(target, 'w', encoding='utf-8') as fh:
                fh.write(text)
        except Exception:
            pass


def _write_json(path: str, payload: Any) -> None:
    targets = [path]
    mirror = _mirror_path(path)
    if mirror:
        targets.append(mirror)
    for target in targets:
        try:
            os.makedirs(os.path.dirname(target) or BASE_DIR, exist_ok=True)
            with open(target, 'w', encoding='utf-8') as fh:
                json.dump(payload, fh, ensure_ascii=False, indent=2)
        except Exception:
            pass


def _call_name(node: ast.AST | None) -> str:
    if node is None:
        return ''
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        base = _call_name(node.value)
        return f'{base}.{node.attr}' if base else node.attr
    if isinstance(node, ast.Call):
        return _call_name(node.func)
    return ''


def _normalize_duplicate_name(name: str) -> str:
    s = re.sub(r'_(?:pro|paso|v)\d+[a-z]?', '', str(name or ''), flags=re.IGNORECASE)
    s = re.sub(r'_fix(?:_[a-z0-9]+)?', '', s, flags=re.IGNORECASE)
    s = re.sub(r'_\d+[a-z]?', '', s, flags=re.IGNORECASE)
    s = re.sub(r'__+', '_', s).strip('_')
    return s or str(name or '')


class _FunctionCollector(ast.NodeVisitor):
    def __init__(self, filename: str) -> None:
        self.filename = filename
        self.class_stack: list[str] = []
        self.classes: list[str] = []
        self.functions: list[dict[str, Any]] = []

    def visit_ClassDef(self, node: ast.ClassDef) -> None:  # noqa: N802
        self.classes.append(node.name)
        self.class_stack.append(node.name)
        self.generic_visit(node)
        self.class_stack.pop()

    def visit_FunctionDef(self, node: ast.FunctionDef) -> None:  # noqa: N802
        self._collect_function(node)

    def visit_AsyncFunctionDef(self, node: ast.AsyncFunctionDef) -> None:  # noqa: N802
        self._collect_function(node)

    def _collect_function(self, node: ast.FunctionDef | ast.AsyncFunctionDef) -> None:
        calls: list[str] = []
        string_literals: list[str] = []
        attrs: list[str] = []
        for child in ast.walk(node):
            if isinstance(child, ast.Call):
                name = _call_name(child.func)
                if name:
                    calls.append(name)
            elif isinstance(child, ast.Constant) and isinstance(child.value, str):
                value = child.value.strip()
                if value and len(value) <= 140:
                    string_literals.append(value)
            elif isinstance(child, ast.Attribute):
                attrs.append(child.attr)
        class_name = self.class_stack[-1] if self.class_stack else ''
        qualname = f'{class_name}.{node.name}' if class_name else node.name
        self.functions.append({
            'file': self.filename,
            'name': node.name,
            'qualname': qualname,
            'class_name': class_name,
            'type': 'method' if class_name else 'function',
            'start_lineno': int(getattr(node, 'lineno', 0) or 0),
            'end_lineno': int(getattr(node, 'end_lineno', getattr(node, 'lineno', 0)) or 0),
            'line_count': int((getattr(node, 'end_lineno', getattr(node, 'lineno', 0)) or 0) - (getattr(node, 'lineno', 0) or 0) + 1),
            'calls': sorted(set(calls)),
            'call_count': len(calls),
            'strings': string_literals[:80],
            'attrs': sorted(set(attrs)),
        })
        self.generic_visit(node)


class TechnicalDiagnostic:
    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._t0 = time.perf_counter()
        self._started_at = _now_iso()
        self._installed = False
        self._session_id = datetime.now().strftime('%Y%m%d_%H%M%S')
        self._seq = 0
        self._stats: dict[str, dict[str, Any]] = {}
        self._slow_threshold_ms = 250.0
        self._installed_hooks: list[dict[str, str]] = []
        self._analysis_cache: dict[str, Any] | None = None
        self._session_events: list[dict[str, Any]] = []
        os.makedirs(CARPETA_DIAGNOSTICO_TECNICO, exist_ok=True)
        atexit.register(self._flush_atexit)
        self._write_install_readme()
        try:
            self._rotar_archivo_eventos_si_corresponde()
        except Exception:
            pass

    def _rotar_archivo_eventos_si_corresponde(self, max_lineas: int = 4000, conservar: int = 1500) -> None:
        # PRO_16 FIX RENDIMIENTO: pro16_diagnostico_eventos.jsonl crecía sin límite
        # (miles de líneas, varios MB) y se releía completo en cada snapshot de
        # arranque, congelando la pantalla de carga varios segundos. Se recorta
        # a un tamaño manejable en vez de dejarlo crecer para siempre.
        try:
            if not os.path.exists(ARCHIVO_EVENTOS_JSONL):
                return
            with open(ARCHIVO_EVENTOS_JSONL, 'r', encoding='utf-8') as fh:
                lineas = fh.readlines()
            if len(lineas) <= max_lineas:
                return
            recortadas = lineas[-conservar:]
            tmp_path = ARCHIVO_EVENTOS_JSONL + '.tmp'
            with open(tmp_path, 'w', encoding='utf-8') as fh:
                fh.writelines(recortadas)
            os.replace(tmp_path, ARCHIVO_EVENTOS_JSONL)
        except Exception:
            pass

    def _write_install_readme(self) -> None:
        lines = [
            'PRO_16 PASO 16A — Diagnóstico técnico integral',
            '',
            'Esta carpeta reúne el mapa maestro técnico generado sobre la base oficial del proyecto.',
            'Se usa para medir, documentar y priorizar sin cambiar todavía el comportamiento visible.',
            '',
            'Entregables principales:',
            '- MAPA_MODULOS_SISTEMA',
            '- INVENTARIO_FUNCIONAL_COMPLETO',
            '- METODOS_GIGANTES_Y_CRITICOS',
            '- MAPA_DE_ARRANQUE_COMPLETO',
            '- FLUJOS_CRITICOS_DEL_SISTEMA',
            '- DUPLICACIONES_Y_BLOQUES_REPETIDOS',
            '- OPERACIONES_BLOQUEANTES_Y_CUELLOS_DE_BOTELLA',
            '- MATRIZ_DE_RIESGO_TECNICO',
            '- PLAN_DE_ATAQUE_PRO16_DESDE_16B',
            '- PRO16_MEDICION_REAL_TIEMPOS_BASE',
            '- PRO16_LINEA_BASE_ARRANQUE',
            '- PRO16_RANKING_TABS_Y_OPERACIONES',
            '- PRO16_ALERTAS_RUNTIME',
            '- pro16_diagnostico_eventos / resumen runtime',
            '',
            f'Generado/actualizado: {_now_iso()}',
        ]
        text = '\n'.join(lines) + '\n'
        _write_text(ARCHIVO_INSTALACION_TXT, text)
        _write_text(ARCHIVO_CARPETA_TXT, text)

    def _append_jsonl(self, path: str, payload: dict[str, Any]) -> None:
        targets = [path]
        mirror = _mirror_path(path)
        if mirror:
            targets.append(mirror)
        for target in targets:
            try:
                os.makedirs(os.path.dirname(target) or BASE_DIR, exist_ok=True)
                with open(target, 'a', encoding='utf-8') as fh:
                    fh.write(json.dumps(payload, ensure_ascii=False) + '\n')
            except Exception:
                pass

    def record_event(
        self,
        name: str,
        elapsed_ms: float,
        *,
        category: str = 'general',
        status: str = 'ok',
        detail: str = '',
        force: bool = False,
        source: str = 'runtime',
    ) -> None:
        event_name = str(name or '').strip() or 'evento'
        category = str(category or 'general').strip() or 'general'
        status = str(status or 'ok').strip() or 'ok'
        detail = str(detail or '').strip()
        elapsed_ms = float(elapsed_ms or 0.0)
        now = _now_iso()
        with self._lock:
            stat = self._stats.setdefault(event_name, {
                'name': event_name,
                'category': category,
                'count': 0,
                'total_ms': 0.0,
                'avg_ms': 0.0,
                'max_ms': 0.0,
                'last_ms': 0.0,
                'last_status': '',
                'last_detail': '',
                'last_at': '',
                'slow_count': 0,
                'error_count': 0,
            })
            stat['count'] += 1
            stat['total_ms'] += elapsed_ms
            stat['avg_ms'] = stat['total_ms'] / max(1, int(stat['count']))
            stat['max_ms'] = max(float(stat.get('max_ms') or 0.0), elapsed_ms)
            stat['last_ms'] = elapsed_ms
            stat['last_status'] = status
            stat['last_detail'] = detail
            stat['last_at'] = now
            if elapsed_ms >= self._slow_threshold_ms:
                stat['slow_count'] += 1
            if status != 'ok':
                stat['error_count'] += 1
            self._seq += 1
            payload = {
                'seq': self._seq,
                'at': now,
                'session_id': self._session_id,
                'name': event_name,
                'category': category,
                'elapsed_ms': round(elapsed_ms, 3),
                'status': status,
                'detail': detail,
                'source': source,
                'force': bool(force),
            }
            self._session_events.append(payload)
        self._append_jsonl(ARCHIVO_EVENTOS_JSONL, payload)
        try:
            from gv_core_perf import profiler as _perf_profiler
            _perf_profiler().record(event_name, elapsed_ms, category=category, extra=detail, force=force, status=status)
        except Exception:
            pass

    def checkpoint(self, name: str, *, category: str = 'arranque', detail: str = '') -> None:
        elapsed_ms = (time.perf_counter() - self._t0) * 1000.0
        self.record_event(name, elapsed_ms, category=category, detail=detail, force=True, source='checkpoint')

    def wrap_callable(
        self,
        func: Callable[..., Any] | None,
        *,
        event_name: str | None = None,
        category: str = 'general',
        detail_getter: Callable[[tuple[Any, ...], dict[str, Any], Any, BaseException | None], str] | None = None,
        force: bool = False,
    ):
        if not callable(func):
            return func
        if getattr(func, '_pro16_diag_wrapped', False):
            return func
        label = str(event_name or getattr(func, '__name__', 'evento') or 'evento')

        @functools.wraps(func)
        def _wrapped(*args: Any, **kwargs: Any):
            started = time.perf_counter()
            result: Any = None
            err: BaseException | None = None
            status = 'ok'
            try:
                result = func(*args, **kwargs)
                return result
            except BaseException as exc:  # noqa: BLE001
                err = exc
                status = f'error:{type(exc).__name__}'
                raise
            finally:
                elapsed_ms = (time.perf_counter() - started) * 1000.0
                detail = ''
                if callable(detail_getter):
                    try:
                        detail = str(detail_getter(args, kwargs, result, err) or '').strip()
                    except Exception as detail_exc:  # noqa: BLE001
                        detail = f'detalle_error={type(detail_exc).__name__}'
                self.record_event(label, elapsed_ms, category=category, status=status, detail=detail, force=force)

        _wrapped._pro16_diag_wrapped = True  # type: ignore[attr-defined]
        _wrapped._pro16_diag_original = func  # type: ignore[attr-defined]
        return _wrapped

    def wrap_method(
        self,
        target: Any,
        method_name: str,
        *,
        event_name: str | None = None,
        category: str = 'general',
        detail_getter: Callable[[tuple[Any, ...], dict[str, Any], Any, BaseException | None], str] | None = None,
        force: bool = False,
    ) -> bool:
        current = getattr(target, method_name, None)
        if not callable(current):
            return False
        if getattr(current, '_pro16_diag_wrapped', False):
            return False
        wrapped = self.wrap_callable(current, event_name=event_name or method_name, category=category, detail_getter=detail_getter, force=force)
        setattr(target, method_name, wrapped)
        try:
            self._installed_hooks.append({
                'target': getattr(target, '__name__', str(target)),
                'method_name': method_name,
                'event_name': str(event_name or method_name),
                'category': category,
            })
        except Exception:
            pass
        return True

    def _guess_domains(self, func_row: dict[str, Any]) -> list[str]:
        haystack = ' '.join([
            func_row.get('name', ''),
            func_row.get('qualname', ''),
            func_row.get('file', ''),
            ' '.join(func_row.get('calls', [])[:80]),
            ' '.join(func_row.get('attrs', [])[:80]),
        ]).lower()
        domains: list[str] = []
        for domain_key, spec in DOMAIN_DEFS.items():
            if any(tok.lower() in haystack for tok in spec['tokens']):
                domains.append(domain_key)
        if not domains:
            domains.append('tabs_ui' if func_row.get('class_name') == 'GestorApp' else 'backend_seguridad')
        return domains

    def _guess_concerns(self, func_row: dict[str, Any]) -> list[str]:
        haystack = ' '.join(func_row.get('calls', []) + func_row.get('strings', []) + func_row.get('attrs', [])).lower()
        concerns: list[str] = []
        for concern_key, patterns in CONCERN_PATTERNS.items():
            if any(p.lower() in haystack for p in patterns):
                concerns.append(concern_key)
        return concerns

    def _guess_blocking_tags(self, func_row: dict[str, Any]) -> list[str]:
        haystack = ' '.join(func_row.get('calls', []) + func_row.get('strings', []) + func_row.get('attrs', [])).lower()
        tags: list[str] = []
        for tag, patterns in BLOCKING_PATTERNS.items():
            if any(p.lower() in haystack for p in patterns):
                tags.append(tag)
        return tags

    @staticmethod
    def _criticidad(line_count: int, concerns_count: int, blocking_count: int) -> str:
        score = int(line_count) + (concerns_count * 80) + (blocking_count * 40)
        if score >= 650:
            return 'crítica'
        if score >= 350:
            return 'alta'
        if score >= 180:
            return 'media'
        return 'baja'

    def _scan_python_files(self) -> dict[str, Any]:
        root = Path(APP_DIR)
        py_files = sorted(p for p in root.glob('*.py') if p.is_file())
        modules: list[dict[str, Any]] = []
        functions: list[dict[str, Any]] = []
        exact_duplicates = Counter()
        normalized_duplicates = Counter()

        for path in py_files:
            text = _safe_read_text(path)
            if not text:
                continue
            try:
                tree = ast.parse(text)
            except Exception:
                continue
            visitor = _FunctionCollector(path.name)
            visitor.visit(tree)
            module_domains = Counter()
            for row in visitor.functions:
                row['domains'] = self._guess_domains(row)
                row['concerns'] = self._guess_concerns(row)
                row['blocking_tags'] = self._guess_blocking_tags(row)
                row['ui_thread_candidate'] = bool(row.get('class_name') == 'GestorApp' or path.name.startswith('gestorfactura'))
                row['mix_score'] = max(0, len(row['concerns']) - 1)
                row['criticidad'] = self._criticidad(row['line_count'], len(row['concerns']), len(row['blocking_tags']))
                row['normalized_name'] = _normalize_duplicate_name(row.get('name', ''))
                row['range'] = f"{row['start_lineno']}-{row['end_lineno']}"
                functions.append(row)
                exact_duplicates[row['name']] += 1
                normalized_duplicates[row['normalized_name']] += 1
                for domain_key in row['domains']:
                    module_domains[domain_key] += 1
            modules.append({
                'module': path.name,
                'line_count': _safe_len(text.splitlines()),
                'size_bytes': path.stat().st_size if path.exists() else 0,
                'class_count': len(visitor.classes),
                'function_count': sum(1 for item in visitor.functions if item['type'] == 'function'),
                'method_count': sum(1 for item in visitor.functions if item['type'] == 'method'),
                'dominant_domains': [key for key, _count in module_domains.most_common(3)],
                'top_local_functions': [
                    {
                        'qualname': item['qualname'],
                        'line_count': item['line_count'],
                        'criticidad': item['criticidad'],
                    }
                    for item in sorted(visitor.functions, key=lambda x: x['line_count'], reverse=True)[:8]
                ],
            })

        functions_sorted = sorted(functions, key=lambda x: (x['line_count'], x['mix_score'], x['call_count']), reverse=True)
        exact_dup_rows = [
            {
                'name': name,
                'count': count,
                'locations': [f"{item['file']}::{item['qualname']}" for item in functions if item['name'] == name][:20],
            }
            for name, count in exact_duplicates.items()
            if count > 1
        ]
        exact_dup_rows.sort(key=lambda x: (x['count'], x['name']), reverse=True)

        normalized_dup_rows = [
            {
                'normalized_name': name,
                'count': count,
                'locations': [f"{item['file']}::{item['qualname']}" for item in functions if item['normalized_name'] == name][:20],
            }
            for name, count in normalized_duplicates.items()
            if count > 1 and len(name) >= 4
        ]
        normalized_dup_rows.sort(key=lambda x: (x['count'], x['normalized_name']), reverse=True)

        tabs_detected = sorted({
            item['name'].replace('_crear_tab_', '')
            for item in functions
            if item['name'].startswith('_crear_tab_')
        })

        function_map = {item['qualname']: item for item in functions}
        for item in functions:
            function_map.setdefault(item['name'], item)

        startup_rows: list[dict[str, Any]] = []
        for name in STARTUP_SEQUENCE:
            item = function_map.get(name)
            if not item:
                continue
            startup_rows.append({
                'name': name,
                'file': item['file'],
                'line_count': item['line_count'],
                'criticidad': item['criticidad'],
                'concerns': item['concerns'],
                'blocking_tags': item['blocking_tags'],
                'calls_preview': item['calls'][:25],
            })

        flows: list[dict[str, Any]] = []
        for flow_name, tokens in FLOW_DEFS:
            candidates = []
            for item in functions:
                haystack = ' '.join([
                    item.get('name', ''),
                    item.get('qualname', ''),
                    item.get('file', ''),
                    ' '.join(item.get('calls', [])[:80]),
                ]).lower()
                if any(tok.lower() in haystack for tok in tokens):
                    candidates.append(item)
            candidates = sorted(candidates, key=lambda x: (x['line_count'], len(x['concerns']), len(x['blocking_tags'])), reverse=True)
            top_items = candidates[:12]
            flows.append({
                'flow': flow_name,
                'tokens': tokens,
                'entry_points': [f"{item['file']}::{item['qualname']}" for item in top_items[:6]],
                'support_modules': sorted({item['file'] for item in top_items}),
                'cross_domains': sorted({DOMAIN_DEFS[d]['label'] for item in top_items for d in item['domains'] if d in DOMAIN_DEFS}),
                'high_risk_methods': [
                    {
                        'qualname': item['qualname'],
                        'file': item['file'],
                        'line_count': item['line_count'],
                        'criticidad': item['criticidad'],
                        'concerns': item['concerns'],
                        'blocking_tags': item['blocking_tags'],
                    }
                    for item in top_items[:8]
                ],
            })

        blocking_candidates = []
        for item in functions:
            if item['blocking_tags'] or item['line_count'] >= 150 or (item['ui_thread_candidate'] and len(item['concerns']) >= 3):
                blocking_candidates.append({
                    'file': item['file'],
                    'qualname': item['qualname'],
                    'line_count': item['line_count'],
                    'criticidad': item['criticidad'],
                    'concerns': item['concerns'],
                    'blocking_tags': item['blocking_tags'],
                    'ui_thread_candidate': item['ui_thread_candidate'],
                    'optimizable': {
                        'diferible': bool(item['ui_thread_candidate'] and ('ui' in item['concerns'] or item['name'].startswith('_crear_tab_'))),
                        'cacheable': bool('persistencia' in item['concerns'] or 'excel' in item['concerns'] or 'red' in item['concerns']),
                        'partializable': bool(item['line_count'] >= 180 or item['mix_score'] >= 2),
                    },
                })
        blocking_candidates.sort(key=lambda x: (len(x['blocking_tags']), x['line_count']), reverse=True)

        risk_rows = []
        for item in RISK_ITEMS:
            matched = []
            for func in functions:
                haystack = ' '.join([func['qualname'], func['name'], func['file']]).lower()
                if any(tok.lower() in haystack for tok in item['target_tokens']):
                    matched.append(func)
            matched = sorted(matched, key=lambda x: (x['line_count'], len(x['concerns']), len(x['blocking_tags'])), reverse=True)
            max_lines = max([m['line_count'] for m in matched] or [0])
            concern_peak = max([len(m['concerns']) for m in matched] or [0])
            blocking_peak = max([len(m['blocking_tags']) for m in matched] or [0])
            impact = 5 if max_lines >= 300 else (4 if max_lines >= 180 else 3)
            frecuencia = 5 if item['key'] in {'startup_monolith', 'facturacion_cross_flow', 'recibos_resumenes'} else 4
            dificultad = 5 if concern_peak >= 4 or max_lines >= 700 else (4 if max_lines >= 250 else 3)
            regresion = 5 if len(matched) >= 3 or blocking_peak >= 2 else 4
            beneficio = 5 if impact >= 4 else 4
            total = impact + frecuencia + dificultad + regresion + beneficio
            prioridad = 'P1 urgente' if total >= 23 else ('P2 alta' if total >= 20 else ('P3 media' if total >= 17 else 'P4 estructural'))
            risk_rows.append({
                'issue_key': item['key'],
                'title': item['title'],
                'impacto_funcional': impact,
                'frecuencia': frecuencia,
                'dificultad_correccion': dificultad,
                'riesgo_regresion': regresion,
                'beneficio_esperado': beneficio,
                'prioridad': prioridad,
                'total': total,
                'matched_targets': [f"{m['file']}::{m['qualname']}" for m in matched[:8]],
                'notes': item['notes'],
            })
        risk_rows.sort(key=lambda x: (x['prioridad'], x['total']), reverse=True)

        return {
            'generated_at': _now_iso(),
            'session_id': self._session_id,
            'root': str(root),
            'python_file_count': len(py_files),
            'modules': sorted(modules, key=lambda x: x['line_count'], reverse=True),
            'functions': functions_sorted,
            'top_functions': functions_sorted[:80],
            'exact_duplicates': exact_dup_rows[:120],
            'normalized_duplicates': normalized_dup_rows[:120],
            'tabs_detected': tabs_detected,
            'startup_rows': startup_rows,
            'flows': flows,
            'blocking_candidates': blocking_candidates[:120],
            'risk_rows': risk_rows,
            'attack_plan': ATTACK_PLAN,
        }

    def _analysis(self) -> dict[str, Any]:
        if self._analysis_cache is None:
            self._analysis_cache = self._scan_python_files()
        return self._analysis_cache

    @staticmethod
    def _fmt_list(items: list[str], max_items: int = 10) -> str:
        if not items:
            return '-'
        return ', '.join(items[:max_items])

    def _render_modules_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — MAPA DE MÓDULOS DEL SISTEMA',
            '',
            f"Generado: {analysis['generated_at']}",
            f"Raíz analizada: {analysis['root']}",
            f"Archivos Python detectados: {analysis['python_file_count']}",
            '',
            'MÓDULOS PRINCIPALES',
            '',
        ]
        for row in analysis['modules']:
            domains = [DOMAIN_DEFS[d]['label'] for d in row.get('dominant_domains', []) if d in DOMAIN_DEFS]
            lines.append(
                f"- {row['module']}: líneas={row['line_count']} | clases={row['class_count']} | funciones={row['function_count']} | métodos={row['method_count']} | dominios={self._fmt_list(domains, 4)}"
            )
        return '\n'.join(lines) + '\n'

    def _render_inventory_txt(self, analysis: dict[str, Any]) -> str:
        domain_map: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for row in analysis['functions']:
            for domain in row.get('domains', []):
                domain_map[domain].append(row)
        lines = [
            'PRO_16 PASO 16A — INVENTARIO FUNCIONAL COMPLETO',
            '',
            'Se agrupan funciones y métodos por dominio funcional para saber qué gobierna cada parte del sistema.',
            '',
            f"Tabs detectadas: {', '.join(analysis['tabs_detected'])}",
            '',
        ]
        for domain_key, spec in DOMAIN_DEFS.items():
            rows = sorted(domain_map.get(domain_key, []), key=lambda x: (x['line_count'], x['call_count']), reverse=True)
            lines.append(spec['label'].upper())
            lines.append(f"Total de funciones/métodos asociados: {len(rows)}")
            for row in rows[:20]:
                lines.append(
                    f"- {row['file']} :: {row['qualname']} | líneas={row['line_count']} | criticidad={row['criticidad']} | concerns={','.join(row['concerns']) or '-'}"
                )
            lines.append('')
        return '\n'.join(lines) + '\n'

    def _render_methods_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — MÉTODOS GIGANTES Y CRÍTICOS',
            '',
            'Ranking por tamaño estático y mezcla de responsabilidades.',
            '',
        ]
        for idx, row in enumerate(analysis['top_functions'][:80], start=1):
            domains = [DOMAIN_DEFS[d]['label'] for d in row['domains'] if d in DOMAIN_DEFS]
            lines.append(
                f"{idx:02d}. {row['file']} :: {row['qualname']} | tipo={row['type']} | líneas={row['line_count']} | rango={row['range']} | criticidad={row['criticidad']} | mezcla={','.join(row['concerns']) or '-'} | bloqueantes={','.join(row['blocking_tags']) or '-'} | dominios={self._fmt_list(domains, 3)}"
            )
        return '\n'.join(lines) + '\n'

    def _render_startup_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — MAPA DE ARRANQUE COMPLETO',
            '',
            'Flujo observado por análisis estático del arranque y helpers relacionados.',
            '',
            'SECUENCIA PRINCIPAL',
            '',
        ]
        for idx, row in enumerate(analysis['startup_rows'], start=1):
            lines.append(
                f"{idx:02d}. {row['name']} | archivo={row['file']} | líneas={row['line_count']} | criticidad={row['criticidad']} | mezcla={','.join(row['concerns']) or '-'} | bloqueantes={','.join(row['blocking_tags']) or '-'}"
            )
            calls_preview = ', '.join(row.get('calls_preview', [])[:18])
            if calls_preview:
                lines.append(f"    llamadas directas relevantes: {calls_preview}")
        lines.extend([
            '',
            'OBSERVACIONES',
            '- _ejecutar_main_si_corresponde decide si corre el programa y engancha debug/limpieza previa.',
            '- _main crea GestorApp y entra en mainloop.',
            '- GestorApp.__init__ concentra creación visual, carga de datos, creación de tabs y refrescos iniciales.',
            '- El login y la validación de despliegue quedan dentro del camino de arranque y usan modales/bloqueos.',
            '- La cola de startup de PRO_15 reduce parte de la carga, pero todavía el constructor central sigue siendo muy pesado.',
            '',
            'CANDIDATOS CLAROS PARA 16C',
            '- Diferir cargas no esenciales al primer uso o a cola post-render.',
            '- Separar validación prelogin/login de la construcción visual mínima.',
            '- Reducir refrescos completos y repo_loads tempranos en el constructor.',
        ])
        return '\n'.join(lines) + '\n'

    def _render_flows_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — FLUJOS CRÍTICOS DEL SISTEMA',
            '',
            'Para cada flujo se listan entradas probables, módulos tocados y métodos de mayor riesgo.',
            '',
        ]
        for flow in analysis['flows']:
            lines.append(flow['flow'].upper())
            lines.append(f"Entradas / puntos principales: {self._fmt_list(flow['entry_points'], 8)}")
            lines.append(f"Módulos involucrados: {self._fmt_list(flow['support_modules'], 10)}")
            lines.append(f"Cruce con dominios: {self._fmt_list(flow['cross_domains'], 8)}")
            lines.append('Métodos de mayor riesgo:')
            for row in flow['high_risk_methods'][:8]:
                lines.append(
                    f"- {row['file']}::{row['qualname']} | líneas={row['line_count']} | criticidad={row['criticidad']} | mezcla={','.join(row['concerns']) or '-'} | bloqueantes={','.join(row['blocking_tags']) or '-'}"
                )
            lines.append('')
        return '\n'.join(lines) + '\n'

    def _render_duplications_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — DUPLICACIONES Y BLOQUES REPETIDOS',
            '',
            'Se listan duplicaciones exactas y familias normalizadas de nombres repetidos.',
            '',
            'DUPLICACIONES EXACTAS RELEVANTES',
            '',
        ]
        for row in analysis['exact_duplicates'][:60]:
            lines.append(f"- {row['name']}: repeticiones={row['count']}")
            for loc in row['locations'][:8]:
                lines.append(f"    · {loc}")
        lines.extend([
            '',
            'FAMILIAS NORMALIZADAS DE DUPLICACIÓN',
            '',
        ])
        for row in analysis['normalized_duplicates'][:60]:
            lines.append(f"- {row['normalized_name']}: variantes={row['count']}")
            for loc in row['locations'][:8]:
                lines.append(f"    · {loc}")
        lines.extend([
            '',
            'LECTURA TÉCNICA',
            '- Hay variantes por paso/fix/version que conviven con nombres casi iguales.',
            '- Esto anticipa lógica repetida en login/seguridad, backend, cheques, clientes/proveedores y refrescos.',
            '- En 16D/16E conviene centralizar helpers compartidos y eliminar bifurcaciones heredadas.',
        ])
        return '\n'.join(lines) + '\n'

    def _render_blocking_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — OPERACIONES BLOQUEANTES Y CUELLOS DE BOTELLA',
            '',
            'Candidatos detectados por mezcla de concerns, tamaño y llamadas potencialmente pesadas.',
            '',
        ]
        for idx, row in enumerate(analysis['blocking_candidates'][:80], start=1):
            opt = row['optimizable']
            lines.append(
                f"{idx:02d}. {row['file']}::{row['qualname']} | líneas={row['line_count']} | criticidad={row['criticidad']} | hilo_principal_probable={'sí' if row['ui_thread_candidate'] else 'no'} | bloqueantes={','.join(row['blocking_tags']) or '-'} | mezcla={','.join(row['concerns']) or '-'} | diferible={'sí' if opt['diferible'] else 'no'} | cacheable={'sí' if opt['cacheable'] else 'no'} | parcializable={'sí' if opt['partializable'] else 'no'}"
            )
        lines.extend([
            '',
            'LECTURA TÉCNICA',
            '- Las operaciones de disco/JSON/Excel/PDF aparecen mezcladas con UI en varios puntos.',
            '- AFIP/BNA/red y chequeos remotos son candidatos naturales a aislar o medir más fino.',
            '- Los métodos gigantes del archivo central son también cuellos de botella por mantenimiento, no solo por tiempo.',
        ])
        return '\n'.join(lines) + '\n'

    def _render_risk_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — MATRIZ DE RIESGO TÉCNICO',
            '',
            'Escala usada: 1 bajo / 5 alto. Prioridad final ordenada por impacto real esperado.',
            '',
        ]
        for row in analysis['risk_rows']:
            lines.append(
                f"- {row['prioridad']} | {row['title']} | impacto={row['impacto_funcional']} | frecuencia={row['frecuencia']} | dificultad={row['dificultad_correccion']} | regresión={row['riesgo_regresion']} | beneficio={row['beneficio_esperado']} | total={row['total']}"
            )
            lines.append(f"  Hallazgos asociados: {self._fmt_list(row['matched_targets'], 8)}")
            lines.append(f"  Nota: {row['notes']}")
        return '\n'.join(lines) + '\n'

    def _render_plan_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 — PLAN DE ATAQUE DESDE 16B',
            '',
            'Plan secuenciado en base al diagnóstico estático y a la instrumentación ya sembrada.',
            '',
        ]
        for step, row in analysis['attack_plan'].items():
            lines.append(step.upper())
            lines.append(f"Objetivo: {row['objetivo']}")
            for action in row['acciones']:
                lines.append(f"- {action}")
            lines.append('')
        return '\n'.join(lines) + '\n'

    def _render_initial_map_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — MAPA INICIAL DEL SISTEMA',
            '',
            f"Generado: {analysis['generated_at']}",
            f"Raíz analizada: {analysis['root']}",
            f"Archivos Python detectados: {analysis['python_file_count']}",
            '',
            'MÓDULOS PRINCIPALES',
            '',
        ]
        for row in analysis['modules'][:40]:
            lines.append(
                f"- {row['module']}: líneas={row['line_count']} | clases={row['class_count']} | funciones={row['function_count']} | métodos={row['method_count']}"
            )
        lines.extend([
            '',
            'TOP 40 FUNCIONES / MÉTODOS MÁS GRANDES',
            '',
        ])
        for row in analysis['top_functions'][:40]:
            lines.append(
                f"- {row['file']} :: {row['qualname']} | tipo={row['type']} | líneas={row['line_count']} | rango={row['range']}"
            )
        lines.extend([
            '',
            'NOMBRES DUPLICADOS RELEVANTES',
            '',
        ])
        for row in analysis['exact_duplicates'][:30]:
            lines.append(f"- {row['name']}: repeticiones={row['count']}")
        return '\n'.join(lines) + '\n'

    def _render_puntos_pesados_txt(self, analysis: dict[str, Any]) -> str:
        lines = [
            'PRO_16 PASO 16A — PUNTOS PESADOS INICIALES',
            '',
            'Ranking inicial por tamaño estático del código.',
            'Estas zonas quedan candidatas para diagnóstico profundo, extracción o partición en pasos siguientes.',
            '',
        ]
        for idx, row in enumerate(analysis['top_functions'][:60], start=1):
            lines.append(
                f"{idx:02d}. {row['file']} :: {row['qualname']} | líneas={row['line_count']} | criticidad={row['criticidad']}"
            )
        return '\n'.join(lines) + '\n'

    def emit_initial_maps(self) -> None:
        analysis = self._analysis()
        _write_json(ARCHIVO_MAPA_JSON, analysis)
        _write_text(ARCHIVO_MAPA_TXT, self._render_initial_map_txt(analysis))
        _write_text(ARCHIVO_PUNTOS_PESADOS_TXT, self._render_puntos_pesados_txt(analysis))

        _write_json(ARCHIVO_MODULOS_JSON, {'modules': analysis['modules'], 'generated_at': analysis['generated_at']})
        _write_text(ARCHIVO_MODULOS_TXT, self._render_modules_txt(analysis))

        _write_json(ARCHIVO_INVENTARIO_JSON, {'generated_at': analysis['generated_at'], 'functions': analysis['functions'], 'tabs_detected': analysis['tabs_detected']})
        _write_text(ARCHIVO_INVENTARIO_TXT, self._render_inventory_txt(analysis))

        _write_json(ARCHIVO_METODOS_JSON, {'generated_at': analysis['generated_at'], 'top_functions': analysis['top_functions']})
        _write_text(ARCHIVO_METODOS_TXT, self._render_methods_txt(analysis))

        _write_json(ARCHIVO_ARRANQUE_JSON, {'generated_at': analysis['generated_at'], 'startup_rows': analysis['startup_rows']})
        _write_text(ARCHIVO_ARRANQUE_TXT, self._render_startup_txt(analysis))

        _write_json(ARCHIVO_FLUJOS_JSON, {'generated_at': analysis['generated_at'], 'flows': analysis['flows']})
        _write_text(ARCHIVO_FLUJOS_TXT, self._render_flows_txt(analysis))

        _write_json(ARCHIVO_DUPLICACIONES_JSON, {
            'generated_at': analysis['generated_at'],
            'exact_duplicates': analysis['exact_duplicates'],
            'normalized_duplicates': analysis['normalized_duplicates'],
        })
        _write_text(ARCHIVO_DUPLICACIONES_TXT, self._render_duplications_txt(analysis))

        _write_json(ARCHIVO_BLOQUEANTES_JSON, {'generated_at': analysis['generated_at'], 'blocking_candidates': analysis['blocking_candidates']})
        _write_text(ARCHIVO_BLOQUEANTES_TXT, self._render_blocking_txt(analysis))

        _write_json(ARCHIVO_RIESGO_JSON, {'generated_at': analysis['generated_at'], 'risk_rows': analysis['risk_rows']})
        _write_text(ARCHIVO_RIESGO_TXT, self._render_risk_txt(analysis))

        _write_json(ARCHIVO_PLAN_JSON, {'generated_at': analysis['generated_at'], 'attack_plan': analysis['attack_plan']})
        _write_text(ARCHIVO_PLAN_TXT, self._render_plan_txt(analysis))

        self._write_install_readme()

    def _load_session_events(self) -> list[dict[str, Any]]:
        # PRO_16 FIX RENDIMIENTO: antes esto releía y parseaba línea por línea
        # TODO pro16_diagnostico_eventos.jsonl (crecía sin límite en disco) cada
        # vez que se pedía un snapshot de arranque, colgando la UI varios
        # segundos (ver _pro15c_finish_splash). Los eventos de la sesión actual
        # ya se guardan en memoria en record_event(); no hace falta ir a disco.
        with self._lock:
            rows = list(self._session_events)
        rows.sort(key=lambda x: (int(x.get('seq') or 0), str(x.get('at') or '')))
        return rows

    @staticmethod
    def _rows_from_events(session_events: list[dict[str, Any]], names: list[str]) -> list[dict[str, Any]]:
        wanted = {str(name) for name in names if str(name).strip()}
        rows = [dict(row) for row in session_events if str(row.get('name') or '') in wanted]
        rows.sort(key=lambda x: (-float(x.get('elapsed_ms') or 0.0), int(x.get('seq') or 0)))
        return rows

    @staticmethod
    def _stats_subset(events: list[dict[str, Any]], categories: set[str] | None = None, name_prefixes: tuple[str, ...] = ()) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        for row in events:
            category = str(row.get('category') or '')
            name = str(row.get('name') or '')
            if categories and category not in categories:
                continue
            if name_prefixes and not any(name.startswith(pref) for pref in name_prefixes):
                continue
            out.append(dict(row))
        out.sort(key=lambda x: (float(x.get('total_ms') or 0.0), float(x.get('max_ms') or 0.0), float(x.get('avg_ms') or 0.0)), reverse=True)
        return out

    @staticmethod
    def _make_recommendations(startup_rows: list[dict[str, Any]], tab_rows: list[dict[str, Any]], critical_rows: list[dict[str, Any]], slow_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
        recs: list[dict[str, Any]] = []
        startup_total = sum(float(row.get('elapsed_ms') or 0.0) for row in startup_rows)
        if startup_total >= 5000.0:
            recs.append({
                'prioridad': 'P1',
                'hallazgo': 'Arranque completo con línea base pesada',
                'detalle': f'La suma de marcas principales de arranque supera {startup_total:.1f} ms.',
                'ataque': 'Mover chequeos y refrescos no obligatorios a diferido en 16C.',
            })
        if tab_rows:
            peor_tab = max(tab_rows, key=lambda x: float(x.get('max_ms') or 0.0))
            if float(peor_tab.get('max_ms') or 0.0) >= 800.0:
                recs.append({
                    'prioridad': 'P1',
                    'hallazgo': 'Creación/cambio de tabs con pico alto',
                    'detalle': f"{peor_tab.get('name')} llegó a {float(peor_tab.get('max_ms') or 0.0):.1f} ms.",
                    'ataque': 'Partir construcción visual inicial y refrescos pesados; dejar carga lazy.',
                })
        if critical_rows:
            peor_critico = max(critical_rows, key=lambda x: float(x.get('max_ms') or 0.0))
            if float(peor_critico.get('max_ms') or 0.0) >= 1200.0:
                recs.append({
                    'prioridad': 'P1',
                    'hallazgo': 'Operación crítica con bloqueo visible',
                    'detalle': f"{peor_critico.get('name')} marcó un pico de {float(peor_critico.get('max_ms') or 0.0):.1f} ms.",
                    'ataque': 'Separar guardado/PDF/red y medir subtramos internos en 16B/16C.',
                })
        if len(slow_rows) >= 5:
            recs.append({
                'prioridad': 'P2',
                'hallazgo': 'Acumulación de eventos lentos en una misma sesión',
                'detalle': f'Se detectaron {len(slow_rows)} eventos por encima del umbral lento.',
                'ataque': 'Atacar primero las repeticiones y refrescos completos que más se reiteran.',
            })
        if not recs:
            recs.append({
                'prioridad': 'P3',
                'hallazgo': 'Sesión sin picos extremos todavía medidos',
                'detalle': 'La base quedó lista para seguir acumulando evidencia real de uso.',
                'ataque': 'Repetir corrida con arranque, cambio de tabs, facturación, recibos y exportaciones.',
            })
        return recs

    def _append_session_history(self, payload: dict[str, Any]) -> None:
        slim = {
            'generated_at': payload.get('generated_at'),
            'session_id': payload.get('session_id'),
            'reason': payload.get('reason'),
            'total_events': payload.get('total_events'),
            'total_event_types': payload.get('total_event_types'),
            'startup_total_ms': payload.get('startup_total_ms'),
            'top_runtime_event': (payload.get('top_total_ms') or [{}])[0] if payload.get('top_total_ms') else {},
            'top_slow_event': (payload.get('slow_runtime_events') or [{}])[0] if payload.get('slow_runtime_events') else {},
        }
        self._append_jsonl(ARCHIVO_HISTORIAL_SESIONES_JSONL, slim)

    def _emit_runtime_reports(self, payload: dict[str, Any]) -> None:
        session_events = self._load_session_events()
        startup_event_names = [
            'ejecutar_main_si_corresponde_pro16',
            'main_principal_pro16',
            'app_init_total_pro16',
            'prelogin_validacion_despliegue_pro16',
            'login_inicial_pro16',
            'init_excel_databases_pro16',
            'startup_enqueue_pro16',
            'startup_run_next_pro16',
            'startup_finish_check_pro16',
            'splash_progress_pro16',
        ]
        startup_rows = self._rows_from_events(session_events, startup_event_names)
        startup_total_ms = round(sum(float(row.get('elapsed_ms') or 0.0) for row in startup_rows), 3)
        startup_payload = {
            'generated_at': payload['generated_at'],
            'session_id': self._session_id,
            'reason': payload['reason'],
            'startup_total_ms': startup_total_ms,
            'startup_events': startup_rows,
        }
        _write_json(ARCHIVO_BASELINE_ARRANQUE_JSON, startup_payload)
        startup_lines = [
            'PRO_16 PASO 16B — LÍNEA BASE DE ARRANQUE',
            '',
            f"Generado: {payload['generated_at']}",
            f"Session ID: {self._session_id}",
            f"Motivo: {payload['reason']}",
            f"Total marcas principales arranque (ms): {startup_total_ms:.2f}",
            '',
            'SECUENCIA MEDIDA',
            '',
        ]
        if not startup_rows:
            startup_lines.append('- Todavía no hay eventos de arranque medidos en esta sesión.')
        else:
            for row in startup_rows:
                detail = str(row.get('detail') or '').strip()
                startup_lines.append(f"- #{row.get('seq')} | {row.get('name')} | {float(row.get('elapsed_ms') or 0.0):.2f} ms | {row.get('status')}")
                if detail:
                    startup_lines.append(f"    detalle: {detail}")
        _write_text(ARCHIVO_BASELINE_ARRANQUE_TXT, '\n'.join(startup_lines) + '\n')

        top_total = [dict(row) for row in payload['events'][:25]]
        top_max = sorted([dict(row) for row in payload['events']], key=lambda x: (float(x.get('max_ms') or 0.0), float(x.get('avg_ms') or 0.0)), reverse=True)[:25]
        tab_rows = self._stats_subset(payload['events'], categories={'tabs', 'ui_tabs'})[:25]
        critical_rows = self._stats_subset(payload['events'], categories={'operacion_critica', 'exportacion', 'pdf', 'red_afip', 'persistencia'})[:35]
        slow_runtime_rows = [dict(row) for row in payload['events'] if int(row.get('slow_count') or 0) > 0]
        slow_runtime_rows.sort(key=lambda x: (int(x.get('slow_count') or 0), float(x.get('max_ms') or 0.0), float(x.get('total_ms') or 0.0)), reverse=True)
        recomendaciones = self._make_recommendations(startup_rows, tab_rows, critical_rows, slow_runtime_rows)

        runtime_payload = {
            'generated_at': payload['generated_at'],
            'session_id': self._session_id,
            'reason': payload['reason'],
            'startup_total_ms': startup_total_ms,
            'top_total_ms': top_total,
            'top_max_ms': top_max,
            'tabs_runtime': tab_rows,
            'critical_runtime': critical_rows,
            'slow_runtime_events': slow_runtime_rows[:40],
            'recommendations': recomendaciones,
            'by_category': payload['categories'],
        }
        _write_json(ARCHIVO_MEDICION_REAL_JSON, runtime_payload)
        lines = [
            'PRO_16 PASO 16B — MEDICIÓN REAL Y TIEMPOS BASE',
            '',
            f"Generado: {payload['generated_at']}",
            f"Session ID: {self._session_id}",
            f"Motivo: {payload['reason']}",
            f"Tipos de evento: {payload['total_event_types']}",
            f"Eventos acumulados: {payload['total_events']}",
            f"Línea base de arranque (ms): {startup_total_ms:.2f}",
            '',
            'TOP POR TIEMPO ACUMULADO',
            '',
        ]
        if not top_total:
            lines.append('- Sin eventos medidos todavía.')
        else:
            for row in top_total:
                lines.append(f"- {row.get('name')} | categoría={row.get('category')} | llamadas={row.get('count')} | total={float(row.get('total_ms') or 0.0):.2f} ms | prom={float(row.get('avg_ms') or 0.0):.2f} ms | pico={float(row.get('max_ms') or 0.0):.2f} ms | lentas={row.get('slow_count')}")
        lines.extend(['', 'TOP POR PICO', ''])
        for row in top_max:
            lines.append(f"- {row.get('name')} | pico={float(row.get('max_ms') or 0.0):.2f} ms | prom={float(row.get('avg_ms') or 0.0):.2f} ms | llamadas={row.get('count')}")
        lines.extend(['', 'RECOMENDACIONES AUTOMÁTICAS', ''])
        for row in recomendaciones:
            lines.append(f"- {row['prioridad']} | {row['hallazgo']}")
            lines.append(f"    detalle: {row['detalle']}")
            lines.append(f"    ataque: {row['ataque']}")
        _write_text(ARCHIVO_MEDICION_REAL_TXT, '\n'.join(lines) + '\n')

        ranking_payload = {
            'generated_at': payload['generated_at'],
            'session_id': self._session_id,
            'reason': payload['reason'],
            'tabs_runtime': tab_rows,
            'critical_runtime': critical_rows,
        }
        _write_json(ARCHIVO_RANKING_RUNTIME_JSON, ranking_payload)
        ranking_lines = [
            'PRO_16 PASO 16B — RANKING DE TABS Y OPERACIONES',
            '',
            f"Generado: {payload['generated_at']}",
            f"Session ID: {self._session_id}",
            '',
            'TABS / RENDER / CAMBIOS',
            '',
        ]
        if not tab_rows:
            ranking_lines.append('- Todavía no hay tabs medidos en esta sesión.')
        else:
            for row in tab_rows:
                ranking_lines.append(f"- {row.get('name')} | total={float(row.get('total_ms') or 0.0):.2f} ms | pico={float(row.get('max_ms') or 0.0):.2f} ms | llamadas={row.get('count')} | lentas={row.get('slow_count')}")
                if row.get('last_detail'):
                    ranking_lines.append(f"    detalle: {row.get('last_detail')}")
        ranking_lines.extend(['', 'OPERACIONES CRÍTICAS / PDF / EXPORTACIÓN / PERSISTENCIA', ''])
        if not critical_rows:
            ranking_lines.append('- Todavía no hay operaciones críticas medidas en esta sesión.')
        else:
            for row in critical_rows:
                ranking_lines.append(f"- {row.get('name')} | categoría={row.get('category')} | total={float(row.get('total_ms') or 0.0):.2f} ms | prom={float(row.get('avg_ms') or 0.0):.2f} ms | pico={float(row.get('max_ms') or 0.0):.2f} ms | llamadas={row.get('count')} | lentas={row.get('slow_count')} | errores={row.get('error_count')}")
                if row.get('last_detail'):
                    ranking_lines.append(f"    detalle: {row.get('last_detail')}")
        _write_text(ARCHIVO_RANKING_RUNTIME_TXT, '\n'.join(ranking_lines) + '\n')

        alertas_lines = [
            'PRO_16 PASO 16B — ALERTAS RUNTIME',
            '',
            f"Generado: {payload['generated_at']}",
            f"Session ID: {self._session_id}",
            '',
        ]
        if not slow_runtime_rows:
            alertas_lines.append('- No se detectaron eventos lentos por encima del umbral en esta sesión.')
        else:
            alertas_lines.append('EVENTOS CON UMBRAL LENTO')
            alertas_lines.append('')
            for row in slow_runtime_rows[:40]:
                alertas_lines.append(f"- {row.get('name')} | categoría={row.get('category')} | lentas={row.get('slow_count')} | pico={float(row.get('max_ms') or 0.0):.2f} ms | total={float(row.get('total_ms') or 0.0):.2f} ms")
        _write_text(ARCHIVO_ALERTAS_RUNTIME_TXT, '\n'.join(alertas_lines) + '\n')

        payload['startup_total_ms'] = startup_total_ms
        payload['top_total_ms'] = top_total
        payload['top_max_runtime_ms'] = top_max
        payload['tabs_runtime'] = tab_rows
        payload['critical_runtime'] = critical_rows
        payload['slow_runtime_events'] = slow_runtime_rows[:40]
        payload['recommendations'] = recomendaciones
        self._append_session_history(payload)

    def emit_runtime_snapshot(self, *, reason: str = 'manual') -> None:
        with self._lock:
            events = sorted(self._stats.values(), key=lambda x: (x['total_ms'], x['max_ms'], x['count']), reverse=True)
            by_category: dict[str, dict[str, Any]] = defaultdict(lambda: {'count': 0, 'total_ms': 0.0, 'max_ms': 0.0})
            for row in events:
                cat = str(row.get('category') or 'general')
                slot = by_category[cat]
                slot['count'] += int(row.get('count') or 0)
                slot['total_ms'] += float(row.get('total_ms') or 0.0)
                slot['max_ms'] = max(float(slot['max_ms'] or 0.0), float(row.get('max_ms') or 0.0))
            payload = {
                'reason': reason,
                'generated_at': _now_iso(),
                'session_id': self._session_id,
                'started_at': self._started_at,
                'base_dir': BASE_DIR,
                'app_dir': APP_DIR,
                'diagnostic_dir': CARPETA_DIAGNOSTICO_TECNICO,
                'log_dir': CARPETA_LOGS,
                'events': events,
                'categories': dict(sorted(by_category.items())),
                'installed_hooks': list(self._installed_hooks),
                'slow_threshold_ms': self._slow_threshold_ms,
                'total_event_types': len(events),
                'total_events': sum(int(item.get('count') or 0) for item in events),
            }
        _write_json(ARCHIVO_RESUMEN_JSON, payload)
        _write_json(ARCHIVO_SESION_JSON, {
            'generated_at': payload['generated_at'],
            'session_id': self._session_id,
            'started_at': self._started_at,
            'base_dir': BASE_DIR,
            'app_dir': APP_DIR,
            'diagnostic_dir': CARPETA_DIAGNOSTICO_TECNICO,
            'log_dir': CARPETA_LOGS,
            'installed_hooks': list(self._installed_hooks),
        })
        lines = [
            'PRO_16 PASO 16A — RESUMEN RUNTIME DEL DIAGNÓSTICO',
            '',
            f"Motivo: {reason}",
            f"Generado: {payload['generated_at']}",
            f"Session ID: {self._session_id}",
            f"Tipos de eventos: {payload['total_event_types']}",
            f"Eventos acumulados: {payload['total_events']}",
            f"Umbral lento (ms): {self._slow_threshold_ms}",
            '',
            'POR CATEGORÍA',
            '',
        ]
        for cat, row in sorted(payload['categories'].items(), key=lambda x: x[1]['total_ms'], reverse=True):
            lines.append(f"- {cat}: eventos={row['count']} | total_ms={row['total_ms']:.2f} | max_ms={row['max_ms']:.2f}")
        lines.extend(['', 'TOP EVENTOS', ''])
        for row in events[:60]:
            lines.append(
                f"- {row['name']} | categoría={row['category']} | count={row['count']} | total_ms={row['total_ms']:.2f} | avg_ms={row['avg_ms']:.2f} | max_ms={row['max_ms']:.2f} | slow={row['slow_count']} | errores={row['error_count']} | último={row['last_status']}"
            )
            if row.get('last_detail'):
                lines.append(f"    detalle: {row['last_detail']}")
        _write_text(ARCHIVO_RESUMEN_TXT, '\n'.join(lines) + '\n')
        self._emit_runtime_reports(payload)

    def _flush_atexit(self) -> None:
        try:
            self.emit_runtime_snapshot(reason='atexit')
        except Exception:
            pass

    @staticmethod
    def _var_value(self_obj: Any, attr_name: str) -> str:
        try:
            var = getattr(self_obj, attr_name, None)
            return str(var.get() or '').strip()
        except Exception:
            return ''

    def _detail_current_main_tab(self, args, _kwargs, _result, _err) -> str:
        try:
            self_obj = args[0]
            nb = getattr(self_obj, 'notebook', None)
            if nb is None:
                return ''
            tab_id = nb.select()
            if not tab_id:
                return ''
            text = nb.tab(tab_id, 'text')
            return f'tab={text}'
        except Exception:
            return ''

    def _detail_current_subtab(self, attr_name: str) -> Callable[[tuple[Any, ...], dict[str, Any], Any, BaseException | None], str]:
        def _getter(args, _kwargs, _result, _err):
            try:
                self_obj = args[0]
                nb = getattr(self_obj, attr_name, None)
                if nb is None:
                    return ''
                tab_id = nb.select()
                if not tab_id:
                    return ''
                return f"{attr_name}={nb.tab(tab_id, 'text')}"
            except Exception:
                return ''
        return _getter

    def install_gestorapp_hooks(self, cls: Any, global_ns: dict[str, Any] | None = None) -> None:
        if self._installed:
            return
        self._installed = True
        self.emit_initial_maps()
        self.checkpoint('pro16_diagnostico_inicializado', detail='helper_cargado_y_reportes_emitidos')

        startup_hooks = [
            ('__init__', 'app_init_total_pro16', 'arranque', True, None),
            ('_init_excel_databases', 'init_excel_databases_pro16', 'arranque', True, None),
            ('_pro12e_validar_despliegue_prelogin', 'prelogin_validacion_despliegue_pro16', 'arranque', True, None),
            ('_pro12a_login_inicial', 'login_inicial_pro16', 'arranque', True, None),
            ('_pro15b_enqueue_startup_task', 'startup_enqueue_pro16', 'arranque', False, lambda a, _k, _r, _e: f"cola={_safe_len(getattr(a[0], '_pro15b_startup_tasks', []) or [])}" if a else ''),
            ('_pro15b_run_next_startup_task', 'startup_run_next_pro16', 'arranque', False, lambda a, _k, _r, _e: f"restantes={_safe_len(getattr(a[0], '_pro15b_startup_tasks', []) or [])}" if a else ''),
            ('_pro15c_splash_set_progress', 'splash_progress_pro16', 'arranque', False, lambda a, _k, _r, _e: f"args={list(a[1:4])}" if len(a) >= 2 else ''),
        ]
        for method_name, event_name, category, force, detail_getter in startup_hooks:
            try:
                self.wrap_method(cls, method_name, event_name=event_name, category=category, detail_getter=detail_getter, force=force)
            except Exception:
                pass

        tab_hooks = [
            ('_crear_tab_listas', 'crear_tab_listas_pro16', 'tabs', True),
            ('_crear_tab_clientes', 'crear_tab_clientes_pro16', 'tabs', True),
            ('_crear_tab_proveedores', 'crear_tab_proveedores_pro16', 'tabs', True),
            ('_crear_tab_compras', 'crear_tab_compras_pro16', 'tabs', True),
            ('_crear_tab_resumenes', 'crear_tab_resumenes_pro16', 'tabs', True),
            ('_crear_tab_recibos', 'crear_tab_recibos_pro16', 'tabs', True),
            ('_crear_tab_cheques', 'crear_tab_cheques_pro16', 'tabs', True),
            ('_crear_tab_caja', 'crear_tab_caja_pro16', 'tabs', True),
            ('_crear_tab_presupuestos', 'crear_tab_presupuestos_pro16', 'tabs', True),
            ('_crear_tab_facturacion', 'crear_tab_facturacion_pro16', 'tabs', True),
            ('_crear_tab_productos', 'crear_tab_productos_pro16', 'tabs', True),
        ]
        for method_name, event_name, category, force in tab_hooks:
            try:
                self.wrap_method(cls, method_name, event_name=event_name, category=category, force=force)
            except Exception:
                pass

        try:
            self.wrap_method(cls, '_on_notebook_tab_changed', event_name='tab_principal_changed_pro16', category='ui_tabs', detail_getter=self._detail_current_main_tab)
        except Exception:
            pass
        try:
            self.wrap_method(cls, '_listas_on_change_tab', event_name='tab_listas_changed_pro16', category='ui_tabs', detail_getter=self._detail_current_subtab('nb_listas'))
        except Exception:
            pass
        try:
            self.wrap_method(cls, '_fac_on_subtab_changed', event_name='tab_facturacion_changed_pro16', category='ui_tabs', detail_getter=self._detail_current_subtab('fac_subnb'))
        except Exception:
            pass

        op_hooks = [
            ('_repo_load_collection', 'repo_load_collection_pro16', 'persistencia', False, None),
            ('_repo_save_collection', 'repo_save_collection_pro16', 'persistencia', False, None),
            ('_repo_save_many', 'repo_save_many_pro16', 'persistencia', False, None),
            ('_render_listas_tabs', 'render_listas_tabs_pro16', 'ui_render', False, None),
            ('_refresh_client_combos', 'refresh_client_combos_pro16', 'ui_render', False, None),
            ('_cli_refrescar_tabla', 'cli_refrescar_tabla_pro16', 'ui_render', False, None),
            ('_prov_refrescar_lista', 'prov_refrescar_lista_pro16', 'ui_render', False, None),
            ('_productos_refrescar', 'productos_refrescar_pro16', 'ui_render', False, None),
            ('_fac_emitir_y_guardar', 'facturacion_emitir_guardar_pro16', 'operacion_critica', True, lambda a, _k, _r, _e: f"cliente={self._var_value(a[0], 'fac_sel_var')} | tipo={self._var_value(a[0], 'fac_tipo_var')}" if a else ''),
            ('_afip_emitir_cae_wsfev1', 'afip_emitir_cae_pro16', 'red_afip', True, None),
            ('_fac_pdf', 'factura_pdf_pro16', 'pdf', False, None),
            ('_fac_pdf_profesional', 'factura_pdf_profesional_pro16', 'pdf', False, None),
            ('_fac_pdf_basico', 'factura_pdf_basico_pro16', 'pdf', False, None),
            ('_fac_store', 'facturacion_store_pro16', 'persistencia', False, None),
            ('_res_generar_stmt', 'resumen_generar_pro16', 'operacion_critica', True, lambda a, _k, _r, _e: f"cliente={self._var_value(a[0], 'res_cliente_var')}" if a else ''),
            ('_res_guardar_saldo_pendiente', 'resumen_guardar_saldo_pro16', 'operacion_critica', False, lambda a, _k, _r, _e: f"cliente={self._var_value(a[0], 'res_cliente_var')}" if a else ''),
            ('_generar_pdf_resumen', 'resumen_pdf_pro16', 'pdf', False, None),
            ('_rec_guardar_y_pdf', 'recibo_guardar_pdf_pro16', 'operacion_critica', True, lambda a, _k, _r, _e: f"cliente={self._var_value(a[0], 'rec_cliente_var')} | forma={self._var_value(a[0], 'rec_forma')}" if a else ''),
            ('_generar_pdf_recibo', 'recibo_pdf_pro16', 'pdf', False, None),
            ('_gestor__pres_generar_pdf', 'presupuesto_pdf_pro16', 'pdf', False, None),
            ('_exportar_datos', 'exportar_datos_pro16', 'exportacion', True, None),
            ('_importar_datos', 'importar_datos_pro16', 'exportacion', True, None),
            ('_fac_rep_export_excel', 'facturacion_export_excel_pro16', 'exportacion', False, None),
            ('_fac_ft_export_excel', 'facturacion_tecnica_export_excel_pro16', 'exportacion', False, None),
            ('_compras_generar_pedido_pdf', 'compras_pedido_pdf_pro16', 'pdf', False, None),
            ('_compras_rep_export_excel', 'compras_export_excel_pro16', 'exportacion', False, None),
            ('_caja_bancos_export_excel', 'caja_bancos_export_excel_pro16', 'exportacion', False, None),
        ]
        for method_name, event_name, category, force, detail_getter in op_hooks:
            try:
                self.wrap_method(cls, method_name, event_name=event_name, category=category, detail_getter=detail_getter, force=force)
            except Exception:
                pass

        def _emit_startup_snapshot(args, _kwargs, _result, _err):
            try:
                self_obj = args[0]
                self_obj.after(2500, lambda: self.emit_runtime_snapshot(reason='startup_baseline_2_5s'))
                self_obj.after(7000, lambda: self.emit_runtime_snapshot(reason='startup_baseline_7s'))
            except Exception:
                pass
            return 'snapshot_programado'

        try:
            self.wrap_method(cls, '_pro15c_schedule_finish_check', event_name='startup_finish_check_pro16', category='arranque', detail_getter=_emit_startup_snapshot, force=False)
        except Exception:
            pass

        if isinstance(global_ns, dict):
            current_main = global_ns.get('_main')
            if callable(current_main) and not getattr(current_main, '_pro16_diag_wrapped', False):
                global_ns['_main'] = self.wrap_callable(current_main, event_name='main_principal_pro16', category='arranque', force=True)
            current_exec = global_ns.get('_ejecutar_main_si_corresponde')
            if callable(current_exec) and not getattr(current_exec, '_pro16_diag_wrapped', False):
                global_ns['_ejecutar_main_si_corresponde'] = self.wrap_callable(current_exec, event_name='ejecutar_main_si_corresponde_pro16', category='arranque', force=True)

        self.emit_runtime_snapshot(reason='hooks_instalados')


diagnostico_pro16 = TechnicalDiagnostic()
