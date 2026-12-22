# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
from datetime import datetime
from typing import Any


PERMISSION_DEFINITIONS: list[dict[str, str]] = [
    {'code': 'acceso_listas', 'label': 'Listas de precios', 'group': 'Módulos'},
    {'code': 'acceso_productos', 'label': 'Productos', 'group': 'Módulos'},
    {'code': 'acceso_clientes', 'label': 'Clientes', 'group': 'Módulos'},
    {'code': 'acceso_proveedores', 'label': 'Proveedores', 'group': 'Módulos'},
    {'code': 'acceso_compras', 'label': 'Compras', 'group': 'Módulos'},
    {'code': 'acceso_resumenes', 'label': 'Resúmenes de cuenta', 'group': 'Módulos'},
    {'code': 'acceso_recibos', 'label': 'Recibos', 'group': 'Módulos'},
    {'code': 'acceso_cheques', 'label': 'Cheques', 'group': 'Módulos'},
    {'code': 'acceso_caja', 'label': 'Caja', 'group': 'Módulos'},
    {'code': 'acceso_presupuestos', 'label': 'Presupuestos', 'group': 'Módulos'},
    {'code': 'acceso_facturacion', 'label': 'Facturación', 'group': 'Módulos'},
    {'code': 'cambiar_usuario', 'label': 'Cambiar usuario operativo', 'group': 'Seguridad'},
    {'code': 'administrar_usuarios', 'label': 'Administrar usuarios', 'group': 'Seguridad'},
    {'code': 'administrar_roles', 'label': 'Administrar roles y permisos', 'group': 'Seguridad'},
    {'code': 'datos_tecnicos', 'label': 'Datos: backend, integridad y pruebas', 'group': 'Datos'},
    {'code': 'datos_versionado', 'label': 'Datos: empaquetado, actualización y rollback', 'group': 'Datos'},
    {'code': 'datos_logs', 'label': 'Datos: logs, backup y mantenimiento', 'group': 'Datos'},

    {'code': 'sistema_diagnosticos', 'label': 'Sistema: diagnósticos y soporte técnico', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_backup_manual', 'label': 'Sistema: crear/ver backups', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_restaurar_backup', 'label': 'Sistema: restaurar backup', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_actualizaciones', 'label': 'Sistema: preparar/ver actualizaciones', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_sync_manual', 'label': 'Sistema: sincronización manual multi-PC', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_conflictos_multipc', 'label': 'Sistema: control de conflictos multi-PC', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_auditoria', 'label': 'Sistema: auditorías y logs', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_cierre_periodo', 'label': 'Sistema: cierre mensual / bloqueo de período', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_reparar_archivos', 'label': 'Sistema: reparar rutas de archivos/PDFs', 'group': 'Acciones · Sistema'},
    {'code': 'sistema_reporte_gerencial', 'label': 'Sistema: reporte general gerencial', 'group': 'Acciones · Sistema'},

    {'code': 'clientes_agregar', 'label': 'Clientes: agregar', 'group': 'Acciones · Clientes'},
    {'code': 'clientes_editar', 'label': 'Clientes: guardar cambios', 'group': 'Acciones · Clientes'},
    {'code': 'clientes_eliminar', 'label': 'Clientes: eliminar', 'group': 'Acciones · Clientes'},

    {'code': 'proveedores_agregar', 'label': 'Proveedores: agregar', 'group': 'Acciones · Proveedores'},
    {'code': 'proveedores_editar', 'label': 'Proveedores: modificar', 'group': 'Acciones · Proveedores'},
    {'code': 'proveedores_eliminar', 'label': 'Proveedores: eliminar', 'group': 'Acciones · Proveedores'},
    {'code': 'proveedores_comprobantes', 'label': 'Proveedores: comprobantes', 'group': 'Acciones · Proveedores'},
    {'code': 'proveedores_pagos', 'label': 'Proveedores: pagos y cheques', 'group': 'Acciones · Proveedores'},

    {'code': 'productos_agregar', 'label': 'Productos: nuevo', 'group': 'Acciones · Productos'},
    {'code': 'productos_editar', 'label': 'Productos: editar', 'group': 'Acciones · Productos'},
    {'code': 'productos_eliminar', 'label': 'Productos: eliminar', 'group': 'Acciones · Productos'},

    {'code': 'compras_eliminar', 'label': 'Compras: eliminar pedido', 'group': 'Acciones · Compras'},
    {'code': 'compras_marcar_comprado', 'label': 'Compras: marcar comprado', 'group': 'Acciones · Compras'},
    {'code': 'compras_pdf', 'label': 'Compras: generar pedido PDF', 'group': 'Acciones · Compras'},
    {'code': 'compras_reportes', 'label': 'Compras: reportes y exportación', 'group': 'Acciones · Compras'},

    {'code': 'resumenes_agregar_item', 'label': 'Resúmenes: agregar ítem', 'group': 'Acciones · Resúmenes'},
    {'code': 'resumenes_eliminar_item', 'label': 'Resúmenes: eliminar ítem', 'group': 'Acciones · Resúmenes'},
    {'code': 'resumenes_generar_pdf', 'label': 'Resúmenes: generar / imprimir / enviar PDF', 'group': 'Acciones · Resúmenes'},
    {'code': 'resumenes_eliminar', 'label': 'Resúmenes: eliminar resumen', 'group': 'Acciones · Resúmenes'},

    {'code': 'recibos_agregar_pago', 'label': 'Recibos: agregar pago', 'group': 'Acciones · Recibos'},
    {'code': 'recibos_eliminar_pago', 'label': 'Recibos: eliminar pago', 'group': 'Acciones · Recibos'},
    {'code': 'recibos_guardar_pdf', 'label': 'Recibos: guardar / PDF', 'group': 'Acciones · Recibos'},
    {'code': 'recibos_editar', 'label': 'Recibos: editar', 'group': 'Acciones · Recibos'},
    {'code': 'recibos_eliminar', 'label': 'Recibos: eliminar', 'group': 'Acciones · Recibos'},

    {'code': 'cheques_agregar', 'label': 'Cheques: agregar', 'group': 'Acciones · Cheques'},
    {'code': 'cheques_editar', 'label': 'Cheques: modificar / aplicar estado', 'group': 'Acciones · Cheques'},
    {'code': 'cheques_eliminar', 'label': 'Cheques: eliminar', 'group': 'Acciones · Cheques'},

    {'code': 'caja_agregar', 'label': 'Caja: agregar movimiento', 'group': 'Acciones · Caja'},
    {'code': 'caja_eliminar', 'label': 'Caja: eliminar movimiento', 'group': 'Acciones · Caja'},
    {'code': 'caja_imprimir', 'label': 'Caja: imprimir', 'group': 'Acciones · Caja'},
    {'code': 'caja_reportes', 'label': 'Caja: reportes y exportación', 'group': 'Acciones · Caja'},

    {'code': 'presupuestos_editar', 'label': 'Presupuestos: editar tabla / guardar borrador', 'group': 'Acciones · Presupuestos'},
    {'code': 'presupuestos_pdf', 'label': 'Presupuestos: generar PDF', 'group': 'Acciones · Presupuestos'},

    {'code': 'facturacion_emitir', 'label': 'Facturación: emitir comprobante', 'group': 'Acciones · Facturación'},
    {'code': 'facturacion_pdf', 'label': 'Facturación: reimprimir / PDF sin CAE', 'group': 'Acciones · Facturación'},
    {'code': 'facturacion_reportes', 'label': 'Facturación: reportes y exportación', 'group': 'Acciones · Facturación'},

    {'code': 'usuarios_alta_edicion', 'label': 'Usuarios: alta y edición', 'group': 'Acciones · Seguridad'},
    {'code': 'usuarios_baja', 'label': 'Usuarios: eliminación', 'group': 'Acciones · Seguridad'},
    {'code': 'usuarios_reset_clave', 'label': 'Usuarios: resetear clave', 'group': 'Acciones · Seguridad'},
    {'code': 'usuarios_recuperacion_admin', 'label': 'Usuarios: recuperación segura de admin', 'group': 'Acciones · Seguridad'},
    {'code': 'roles_alta_edicion', 'label': 'Roles: alta, edición y duplicado', 'group': 'Acciones · Seguridad'},
    {'code': 'roles_baja', 'label': 'Roles: eliminación / activar / desactivar', 'group': 'Acciones · Seguridad'},
    {'code': 'auditoria_exportar', 'label': 'Auditoría: exportar', 'group': 'Acciones · Reportes'},
    {'code': 'concurrencia_exportar', 'label': 'Concurrencia: exportar reporte', 'group': 'Acciones · Reportes'},
    {'code': 'seguridad_exportar', 'label': 'Seguridad operativa: exportar reporte', 'group': 'Acciones · Reportes'},
    {'code': 'escalabilidad_exportar', 'label': 'Escalabilidad: exportar reporte', 'group': 'Acciones · Reportes'},
]

PERMISSION_CODES = [item['code'] for item in PERMISSION_DEFINITIONS]
_PERMISSION_LABELS = {item['code']: item['label'] for item in PERMISSION_DEFINITIONS}

FINE_PERMISSION_FALLBACKS: dict[str, tuple[str, ...]] = {
    'clientes_agregar': ('acceso_clientes',),
    'clientes_editar': ('acceso_clientes',),
    'clientes_eliminar': ('acceso_clientes',),
    'proveedores_agregar': ('acceso_proveedores',),
    'proveedores_editar': ('acceso_proveedores',),
    'proveedores_eliminar': ('acceso_proveedores',),
    'proveedores_comprobantes': ('acceso_proveedores',),
    'proveedores_pagos': ('acceso_proveedores', 'acceso_cheques'),
    'productos_agregar': ('acceso_productos',),
    'productos_editar': ('acceso_productos',),
    'productos_eliminar': ('acceso_productos',),
    'compras_eliminar': ('acceso_compras',),
    'compras_marcar_comprado': ('acceso_compras',),
    'compras_pdf': ('acceso_compras',),
    'compras_reportes': ('acceso_compras',),
    'resumenes_agregar_item': ('acceso_resumenes',),
    'resumenes_eliminar_item': ('acceso_resumenes',),
    'resumenes_generar_pdf': ('acceso_resumenes',),
    'resumenes_eliminar': ('acceso_resumenes',),
    'recibos_agregar_pago': ('acceso_recibos',),
    'recibos_eliminar_pago': ('acceso_recibos',),
    'recibos_guardar_pdf': ('acceso_recibos',),
    'recibos_editar': ('acceso_recibos',),
    'recibos_eliminar': ('acceso_recibos',),
    'cheques_agregar': ('acceso_cheques',),
    'cheques_editar': ('acceso_cheques',),
    'cheques_eliminar': ('acceso_cheques',),
    'caja_agregar': ('acceso_caja',),
    'caja_eliminar': ('acceso_caja',),
    'caja_imprimir': ('acceso_caja',),
    'caja_reportes': ('acceso_caja',),
    'presupuestos_editar': ('acceso_presupuestos',),
    'presupuestos_pdf': ('acceso_presupuestos',),
    'facturacion_emitir': ('acceso_facturacion',),
    'facturacion_pdf': ('acceso_facturacion',),
    'facturacion_reportes': ('acceso_facturacion',),
    'usuarios_alta_edicion': ('administrar_usuarios',),
    'usuarios_baja': ('administrar_usuarios',),
    'usuarios_reset_clave': ('administrar_usuarios',),
    'usuarios_recuperacion_admin': ('administrar_usuarios',),
    'roles_alta_edicion': ('administrar_roles',),
    'roles_baja': ('administrar_roles',),
    'auditoria_exportar': ('datos_logs', 'administrar_usuarios', 'administrar_roles'),
    'concurrencia_exportar': ('datos_logs', 'administrar_usuarios', 'administrar_roles'),
    'seguridad_exportar': ('datos_logs', 'administrar_usuarios', 'administrar_roles'),
    'escalabilidad_exportar': ('datos_logs', 'administrar_usuarios', 'administrar_roles'),
}


ROLE_TEMPLATES: list[dict[str, Any]] = [
    {
        'nombre': 'Administrador',
        'descripcion': 'Acceso total a módulos, datos técnicos, usuarios y permisos.',
        'permisos': {code: True for code in PERMISSION_CODES},
        'editable': False,
    },
    {
        'nombre': 'Operador',
        'descripcion': 'Acceso operativo a los módulos principales, sin tareas técnicas ni administración.',
        'permisos': {
            'acceso_listas': True,
            'acceso_productos': True,
            'acceso_clientes': True,
            'acceso_proveedores': True,
            'acceso_compras': True,
            'acceso_resumenes': True,
            'acceso_recibos': True,
            'acceso_cheques': True,
            'acceso_caja': True,
            'acceso_presupuestos': True,
            'acceso_facturacion': True,
            'cambiar_usuario': True,
        },
        'editable': False,
    },
    {
        'nombre': 'Ventas',
        'descripcion': 'Clientes, presupuestos, facturación, resúmenes y recibos.',
        'permisos': {
            'acceso_listas': True,
            'acceso_productos': True,
            'acceso_clientes': True,
            'acceso_resumenes': True,
            'acceso_recibos': True,
            'acceso_presupuestos': True,
            'acceso_facturacion': True,
            'cambiar_usuario': True,
        },
        'editable': False,
    },
    {
        'nombre': 'Compras',
        'descripcion': 'Proveedores, compras, productos y cheques.',
        'permisos': {
            'acceso_listas': True,
            'acceso_productos': True,
            'acceso_proveedores': True,
            'acceso_compras': True,
            'acceso_cheques': True,
            'cambiar_usuario': True,
        },
        'editable': False,
    },
    {
        'nombre': 'Caja',
        'descripcion': 'Caja, cheques, recibos y resúmenes de cuenta.',
        'permisos': {
            'acceso_clientes': True,
            'acceso_resumenes': True,
            'acceso_recibos': True,
            'acceso_cheques': True,
            'acceso_caja': True,
            'cambiar_usuario': True,
        },
        'editable': False,
    },
]


def _now_iso() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def blank_permissions(default: bool = False) -> dict[str, bool]:
    return {code: bool(default) for code in PERMISSION_CODES}


def _copy_permissions(permisos: Any, *, default: bool = False) -> dict[str, bool]:
    base = blank_permissions(default)
    if isinstance(permisos, dict):
        for code in PERMISSION_CODES:
            if code in permisos:
                base[code] = bool(permisos.get(code))
        for code, fallbacks in FINE_PERMISSION_FALLBACKS.items():
            if code not in permisos:
                base[code] = any(bool(permisos.get(dep)) for dep in fallbacks)
    return base


def _normalize_role(item: dict[str, Any]) -> dict[str, Any]:
    raw = dict(item or {})
    nombre = str(raw.get('nombre') or '').strip() or 'Rol'
    editable = bool(raw.get('editable', True))
    permisos = _copy_permissions(raw.get('permisos'), default=False)
    if nombre.lower() == 'administrador':
        permisos = blank_permissions(True)
        editable = False
    return {
        'id': int(raw.get('id') or 0),
        'nombre': nombre,
        'descripcion': str(raw.get('descripcion') or '').strip(),
        'activo': bool(raw.get('activo', True)),
        'editable': editable,
        'permisos': permisos,
        'creado_at': str(raw.get('creado_at') or _now_iso()),
        'actualizado_at': str(raw.get('actualizado_at') or raw.get('creado_at') or _now_iso()),
    }


def _role_from_template(role_id: int, template: dict[str, Any]) -> dict[str, Any]:
    item = {
        'id': int(role_id),
        'nombre': str(template.get('nombre') or '').strip() or f'Rol {role_id}',
        'descripcion': str(template.get('descripcion') or '').strip(),
        'activo': True,
        'editable': bool(template.get('editable', True)),
        'permisos': _copy_permissions(template.get('permisos'), default=False),
        'creado_at': _now_iso(),
        'actualizado_at': _now_iso(),
    }
    return _normalize_role(item)


def _infer_template_for_unknown_role(nombre: str) -> dict[str, Any]:
    text = str(nombre or '').strip() or 'Operador'
    lower = text.lower()
    if lower == 'administrador' or 'admin' in lower:
        return {
            'nombre': text,
            'descripcion': 'Rol inferido automáticamente con acceso total por compatibilidad.',
            'permisos': blank_permissions(True),
            'editable': True,
        }
    base = blank_permissions(False)
    for code in PERMISSION_CODES:
        if code.startswith('acceso_'):
            base[code] = True
    base['cambiar_usuario'] = True
    return {
        'nombre': text,
        'descripcion': 'Rol inferido automáticamente desde usuarios existentes.',
        'permisos': base,
        'editable': True,
    }


def ensure_roles_payload(payload: Any, *, required_role_names: list[str] | None = None) -> dict[str, Any]:
    data = copy.deepcopy(payload) if isinstance(payload, dict) else {'_meta': {'next_id': 1}, 'items': []}
    meta = data.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        data['_meta'] = meta
    meta['next_id'] = int(meta.get('next_id') or 1)
    items = data.get('items')
    if not isinstance(items, list):
        items = []
    clean: list[dict[str, Any]] = []
    seen: set[str] = set()
    max_id = 0
    for raw in items:
        if not isinstance(raw, dict):
            continue
        item = _normalize_role(raw)
        if item['id'] <= 0:
            continue
        key = item['nombre'].strip().lower()
        if not key or key in seen:
            continue
        seen.add(key)
        clean.append(item)
        max_id = max(max_id, int(item['id']))
    if not clean:
        for template in ROLE_TEMPLATES:
            max_id += 1
            role = _role_from_template(max_id, template)
            clean.append(role)
            seen.add(role['nombre'].strip().lower())
    else:
        for template in ROLE_TEMPLATES:
            key = str(template.get('nombre') or '').strip().lower()
            if key and key not in seen:
                max_id += 1
                role = _role_from_template(max_id, template)
                clean.append(role)
                seen.add(key)
    for role_name in list(required_role_names or []):
        key = str(role_name or '').strip().lower()
        if key and key not in seen:
            max_id += 1
            role = _role_from_template(max_id, _infer_template_for_unknown_role(role_name))
            clean.append(role)
            seen.add(key)
    meta['next_id'] = max(int(meta.get('next_id') or 1), max_id + 1)
    clean.sort(key=lambda it: ((not bool(it.get('activo', True))), str(it.get('nombre') or '').lower()))
    data['items'] = clean
    return data


def list_roles(payload: Any) -> list[dict[str, Any]]:
    return copy.deepcopy(ensure_roles_payload(payload).get('items') or [])


def find_role(payload: Any, *, role_id: int | None = None, nombre: str | None = None) -> dict[str, Any] | None:
    wanted = str(nombre or '').strip().lower()
    for item in ensure_roles_payload(payload).get('items') or []:
        if role_id is not None and int(item.get('id') or 0) == int(role_id):
            return copy.deepcopy(item)
        if wanted and str(item.get('nombre') or '').strip().lower() == wanted:
            return copy.deepcopy(item)
    return None


def upsert_role(payload: Any, *, role_id: int | None = None, nombre: str, descripcion: str = '', activo: bool = True, permisos: dict[str, Any] | None = None) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_roles_payload(payload)
    nombre = str(nombre or '').strip()
    if not nombre:
        raise ValueError('El nombre del rol no puede quedar vacío.')
    wanted = nombre.lower()
    items = data.get('items') or []
    current = None
    for item in items:
        if str(item.get('nombre') or '').strip().lower() == wanted and int(item.get('id') or 0) != int(role_id or 0):
            raise ValueError('Ya existe un rol con ese nombre.')
        if role_id is not None and int(item.get('id') or 0) == int(role_id):
            current = item
    if current is None:
        new_id = int(data.setdefault('_meta', {}).get('next_id') or 1)
        data['_meta']['next_id'] = new_id + 1
        current = _normalize_role({
            'id': new_id,
            'nombre': nombre,
            'descripcion': descripcion,
            'activo': activo,
            'editable': True,
            'permisos': _copy_permissions(permisos),
            'creado_at': _now_iso(),
            'actualizado_at': _now_iso(),
        })
        items.append(current)
    else:
        current['nombre'] = nombre
        current['descripcion'] = str(descripcion or '').strip()
        if str(current.get('nombre') or '').strip().lower() == 'administrador':
            current['activo'] = True
            current['editable'] = False
            current['permisos'] = blank_permissions(True)
        else:
            current['activo'] = bool(activo)
            current['permisos'] = _copy_permissions(permisos)
        current['actualizado_at'] = _now_iso()
    data['items'] = ensure_roles_payload({'_meta': data.get('_meta', {}), 'items': items}).get('items') or []
    out = find_role(data, role_id=int(current.get('id') or 0)) or _normalize_role(current)
    return data, out


def delete_role(payload: Any, role_id: int, *, users_payload: Any = None) -> dict[str, Any]:
    data = ensure_roles_payload(payload)
    items = list(data.get('items') or [])
    kept: list[dict[str, Any]] = []
    removed = None
    for item in items:
        if int(item.get('id') or 0) == int(role_id):
            removed = item
            continue
        kept.append(item)
    if removed is None:
        raise ValueError('Rol no encontrado.')
    if str(removed.get('nombre') or '').strip().lower() == 'administrador':
        raise ValueError('No se puede eliminar el rol Administrador.')
    if isinstance(users_payload, dict):
        users = users_payload.get('items') or []
    else:
        users = []
    assigned = [u for u in users if str(u.get('rol') or '').strip().lower() == str(removed.get('nombre') or '').strip().lower()]
    if assigned:
        raise ValueError('No se puede eliminar un rol que todavía está asignado a usuarios.')
    data['items'] = kept
    return ensure_roles_payload(data)


def set_role_active(payload: Any, role_id: int, activo: bool, *, users_payload: Any = None) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_roles_payload(payload)
    found = None
    target_name = ''
    for item in data.get('items') or []:
        if int(item.get('id') or 0) == int(role_id):
            found = item
            target_name = str(item.get('nombre') or '').strip()
            break
    if found is None:
        raise ValueError('Rol no encontrado.')
    if target_name.lower() == 'administrador' and not bool(activo):
        raise ValueError('No se puede desactivar el rol Administrador.')
    if not bool(activo) and isinstance(users_payload, dict):
        users = users_payload.get('items') or []
        assigned = [u for u in users if bool(u.get('activo', True)) and str(u.get('rol') or '').strip().lower() == target_name.lower()]
        if assigned:
            raise ValueError('No se puede desactivar un rol que está asignado a usuarios activos.')
    found['activo'] = bool(activo)
    found['actualizado_at'] = _now_iso()
    return data, copy.deepcopy(found)


def role_permissions(payload_roles: Any, role_name: str | None) -> dict[str, bool]:
    data = ensure_roles_payload(payload_roles, required_role_names=[role_name] if role_name else None)
    found = find_role(data, nombre=role_name or '')
    if found and bool(found.get('activo', True)):
        return _copy_permissions(found.get('permisos'))
    if str(role_name or '').strip().lower() == 'administrador':
        return blank_permissions(True)
    return blank_permissions(False)


def role_permission_count(role: dict[str, Any] | None) -> int:
    perms = _copy_permissions((role or {}).get('permisos'))
    return sum(1 for value in perms.values() if value)


def user_has_permission(payload_roles: Any, user: dict[str, Any] | None, code: str) -> bool:
    if code not in PERMISSION_CODES:
        return False
    role_name = str((user or {}).get('rol') or '').strip()
    perms = role_permissions(payload_roles, role_name)
    return bool(perms.get(code))


def labels_for_permissions(codes: list[str] | tuple[str, ...] | set[str]) -> list[str]:
    out = []
    for code in list(codes or []):
        lbl = _PERMISSION_LABELS.get(str(code))
        if lbl:
            out.append(lbl)
    return out
