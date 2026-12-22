# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import ipaddress
import json
import os
import socket
import zipfile
from dataclasses import asdict, dataclass
from datetime import datetime
from typing import Any

import gv_core_config as cfg
from gv_core_logs import cleanup_old_logs, log_event, log_exception, recent_logs_snapshot, summarize_logs
from gv_data_repositories import PostgresRepository, RepositoryRegistry, build_default_file_map, _sanitize_for_json

ARCHIVO_DATA_BACKEND = os.path.join(cfg.BASE_DIR, "data_backend_config.json")


@dataclass
class BackendConfig:
    mode: str = "local_json"
    host: str = "127.0.0.1"
    port: int = 5432
    dbname: str = "gestion_varitambo"
    user: str = "postgres"
    password: str = ""
    schema: str = "public"
    sslmode: str = "prefer"

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> "BackendConfig":
        data = dict(data or {})
        try:
            data["port"] = int(data.get("port", 5432) or 5432)
        except Exception:
            data["port"] = 5432
        return cls(
            mode=str(data.get("mode") or "local_json"),
            host=str(data.get("host") or "127.0.0.1"),
            port=int(data.get("port") or 5432),
            dbname=str(data.get("dbname") or "gestion_varitambo"),
            user=str(data.get("user") or "postgres"),
            password=str(data.get("password") or ""),
            schema=str(data.get("schema") or "public"),
            sslmode=str(data.get("sslmode") or "prefer"),
        )


def _read_json(path: str, default: Any):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def _safe_count(data: Any) -> int:
    try:
        return len(data)
    except Exception:
        return 0


def _container_name(data: Any) -> str:
    if isinstance(data, dict):
        return "dict"
    if isinstance(data, list):
        return "list"
    if data is None:
        return "none"
    return type(data).__name__


def load_backend_config(path: str = ARCHIVO_DATA_BACKEND) -> BackendConfig:
    return BackendConfig.from_dict(_read_json(path, {}))


def save_backend_config(config: BackendConfig | dict[str, Any], path: str = ARCHIVO_DATA_BACKEND) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    data = asdict(config) if isinstance(config, BackendConfig) else dict(config or {})
    if "password" in data and data.get("password") is None:
        data["password"] = ""
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    try:
        log_event("DATOS", "Configuración de backend guardada", detalle=f"Modo={data.get('mode','local_json')} | Archivo={os.path.basename(path)}")
    except Exception:
        pass
    return path


def detect_postgres_driver() -> str:
    try:
        import psycopg  # noqa: F401
        return "psycopg"
    except Exception:
        pass
    try:
        import psycopg2  # noqa: F401
        return "psycopg2"
    except Exception:
        pass
    return ""


def build_dsn(config: BackendConfig | dict[str, Any]) -> str:
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    return (
        f"host={cfg_obj.host} port={cfg_obj.port} dbname={cfg_obj.dbname} "
        f"user={cfg_obj.user} password={cfg_obj.password} sslmode={cfg_obj.sslmode}"
    )



def _v119uu2_postgres_tcp_precheck(config: BackendConfig | dict[str, Any] | None = None, timeout: float = 1.5) -> tuple[bool, str]:
    """Chequeo TCP corto para no dejar el arranque esperando psycopg si el servidor no responde."""
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    host = str(getattr(cfg_obj, 'host', '') or '127.0.0.1')
    try:
        port = int(getattr(cfg_obj, 'port', 5432) or 5432)
    except Exception:
        port = 5432
    try:
        with socket.create_connection((host, port), timeout=max(0.5, min(float(timeout or 1.5), 3.0))):
            return True, f"TCP OK {host}:{port}"
    except Exception as exc:
        return False, f"{type(exc).__name__}: {exc}"


def test_postgres_connection(config: BackendConfig | dict[str, Any] | None = None) -> tuple[bool, str]:
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    driver = detect_postgres_driver()
    if not driver:
        return False, "No está instalado psycopg ni psycopg2"
    try:
        if driver == "psycopg":
            import psycopg
            with psycopg.connect(
                host=cfg_obj.host,
                port=cfg_obj.port,
                dbname=cfg_obj.dbname,
                user=cfg_obj.user,
                password=cfg_obj.password,
                sslmode=cfg_obj.sslmode,
                connect_timeout=4,
            ) as conn:
                with conn.cursor() as cur:
                    cur.execute("select current_database(), current_schema()")
                    row = cur.fetchone() or (cfg_obj.dbname, cfg_obj.schema)
        else:
            import psycopg2
            conn = psycopg2.connect(
                host=cfg_obj.host,
                port=cfg_obj.port,
                dbname=cfg_obj.dbname,
                user=cfg_obj.user,
                password=cfg_obj.password,
                sslmode=cfg_obj.sslmode,
                connect_timeout=4,
            )
            try:
                cur = conn.cursor()
                cur.execute("select current_database(), current_schema()")
                row = cur.fetchone() or (cfg_obj.dbname, cfg_obj.schema)
                cur.close()
            finally:
                conn.close()
        return True, f"Conexión correcta a {row[0]} / esquema {row[1]}"
    except Exception as exc:
        return False, f"No se pudo conectar: {type(exc).__name__}: {exc}"


def exportable_backend_config(config: BackendConfig | dict[str, Any] | None = None) -> dict[str, Any]:
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    return {
        "mode": str(cfg_obj.mode or "local_json"),
        "host": str(cfg_obj.host or "127.0.0.1"),
        "port": int(cfg_obj.port or 5432),
        "dbname": str(cfg_obj.dbname or "gestion_varitambo"),
        "user": str(cfg_obj.user or "postgres"),
        "password": str(cfg_obj.password or ""),
        "schema": str(cfg_obj.schema or "public"),
        "sslmode": str(cfg_obj.sslmode or "prefer"),
    }


def _normalize_host_text(host: Any) -> str:
    text = str(host or "").strip()
    if text.startswith('[') and text.endswith(']'):
        text = text[1:-1].strip()
    return text


def _collect_local_hostnames() -> set[str]:
    values: set[str] = set()
    for getter in (socket.gethostname, socket.getfqdn):
        try:
            value = str(getter() or '').strip().lower()
        except Exception:
            value = ''
        if value:
            values.add(value)
            if '.' in value:
                values.add(value.split('.', 1)[0])
    return values


def _resolve_host_addresses(host: str) -> tuple[list[str], str]:
    text = _normalize_host_text(host)
    if not text:
        return [], 'Host vacío'
    try:
        infos = socket.getaddrinfo(text, None)
    except Exception as exc:
        return [], f'{type(exc).__name__}: {exc}'
    rows: list[str] = []
    seen: set[str] = set()
    for info in infos:
        try:
            value = str((info[4] or [''])[0] or '').strip()
        except Exception:
            value = ''
        if value and value not in seen:
            seen.add(value)
            rows.append(value)
    return rows, ''


def analyze_multi_pc_target(config: BackendConfig | dict[str, Any] | None = None) -> dict[str, Any]:
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    host = _normalize_host_text(cfg_obj.host)
    host_lower = host.lower()
    local_names = _collect_local_hostnames()
    local_alias = host_lower in {'', 'localhost', '127.0.0.1', '::1', '0.0.0.0'}
    if host_lower in local_names:
        local_alias = True

    ip_direct = None
    if host and not local_alias:
        try:
            ip_direct = ipaddress.ip_address(host)
        except Exception:
            ip_direct = None
    if ip_direct is not None and (ip_direct.is_loopback or ip_direct.is_unspecified):
        local_alias = True

    resolved_addresses, resolve_error = _resolve_host_addresses(host) if host else ([], 'Host vacío')
    resolved_ip_objs = []
    for value in resolved_addresses:
        try:
            resolved_ip_objs.append(ipaddress.ip_address(value))
        except Exception:
            pass

    classification = 'sin_host'
    summary = 'Host sin definir'
    if local_alias:
        classification = 'local'
        summary = 'Host local a esta PC'
    elif resolved_ip_objs:
        if all(ip.is_loopback or ip.is_unspecified for ip in resolved_ip_objs):
            classification = 'local'
            summary = 'Host resuelve a loopback/local'
        elif any(ip.is_private for ip in resolved_ip_objs):
            classification = 'red_privada'
            summary = 'Host de red privada / LAN'
        else:
            classification = 'remoto'
            summary = 'Host remoto / público / DNS'
    elif host:
        classification = 'sin_resolver'
        summary = 'Host no resolvible desde esta PC'

    warnings: list[str] = []
    recommendations: list[str] = []
    mode_is_postgres = str(cfg_obj.mode or '').strip().lower() == 'postgres'
    host_multi_pc_ok = classification in {'red_privada', 'remoto'}

    if not mode_is_postgres:
        warnings.append('El modo actual es local_json. Para una base central compartida entre varias PCs el sistema debe usar PostgreSQL.')
        recommendations.append('Cambiá el modo a postgres y apuntá al servidor central antes de usar varias PCs.')
    if classification == 'local':
        warnings.append('El host configurado es local (localhost / 127.0.0.1 / nombre de esta PC). Eso sirve para una sola PC, no para varias PCs reales.')
        recommendations.append('Usá la IP privada o el nombre de red del servidor PostgreSQL central, por ejemplo 192.168.x.x o un DNS interno.')
    elif classification == 'sin_resolver' and host:
        warnings.append('No se pudo resolver el host configurado desde esta instalación.')
        recommendations.append('Revisá el nombre/IP del servidor, el DNS o el archivo hosts antes de replicar la conexión en otras PCs.')
    elif classification == 'red_privada':
        recommendations.append('La configuración apunta a una red privada. Verificá que todas las PCs puedan llegar a ese host y que el puerto esté abierto.')
    elif classification == 'remoto':
        recommendations.append('La configuración apunta a un host remoto. Verificá latencia, firewall y credenciales antes de habilitar varias PCs.')

    if mode_is_postgres and not detect_postgres_driver():
        warnings.append('Falta el driver psycopg/psycopg2 en Python para usar PostgreSQL.')
        recommendations.append('Instalá psycopg o psycopg2 en cada PC cliente.')

    return {
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'mode': str(cfg_obj.mode or 'local_json'),
        'host': host,
        'port': int(cfg_obj.port or 5432),
        'dbname': str(cfg_obj.dbname or ''),
        'user': str(cfg_obj.user or ''),
        'schema': str(cfg_obj.schema or ''),
        'sslmode': str(cfg_obj.sslmode or ''),
        'driver': detect_postgres_driver(),
        'classification': classification,
        'summary': summary,
        'local_alias': bool(local_alias),
        'host_multi_pc_ok': bool(host_multi_pc_ok),
        'resolved_addresses': resolved_addresses,
        'resolve_error': resolve_error,
        'warnings': warnings,
        'recommendations': recommendations,
    }


def format_multi_pc_diagnostic(diag: dict[str, Any] | None) -> str:
    diag = dict(diag or {})
    lines = [
        'GESTOR COMERCIAL - DIAGNÓSTICO DE CONEXIÓN MULTI-PC',
        '=' * 58,
        f"Generado: {diag.get('generated_at', '')}",
        '',
        'CONFIGURACIÓN',
        '-' * 58,
        f"Modo: {diag.get('mode', '')}",
        f"Host: {diag.get('host', '') or '(vacío)'}",
        f"Puerto: {diag.get('port', '')}",
        f"Base: {diag.get('dbname', '')}",
        f"Usuario: {diag.get('user', '')}",
        f"Schema: {diag.get('schema', '')}",
        f"SSL: {diag.get('sslmode', '')}",
        f"Driver PostgreSQL: {diag.get('driver') or 'no instalado'}",
        '',
        'ANÁLISIS DE HOST',
        '-' * 58,
        f"Clasificación: {diag.get('classification', '')}",
        f"Resumen: {diag.get('summary', '')}",
    ]
    resolved = list(diag.get('resolved_addresses') or [])
    if resolved:
        lines.append(f"IPs resueltas: {', '.join(resolved)}")
    else:
        lines.append(f"IPs resueltas: (sin resolver) {diag.get('resolve_error', '') or ''}".rstrip())

    checks = list(diag.get('checks') or [])
    if checks:
        lines.extend(['', 'VALIDACIONES', '-' * 58])
        for row in checks:
            lines.append(f"- {row.get('name', '')}: {'OK' if row.get('ok') else 'ERROR'} | {row.get('detail', '')}")

    conn = dict(diag.get('connection_test') or {})
    if conn:
        lines.extend(['', 'PRUEBA DE CONEXIÓN', '-' * 58])
        lines.append(f"Resultado: {'OK' if conn.get('ok') else 'ERROR'}")
        lines.append(str(conn.get('message') or ''))

    warnings = list(diag.get('warnings') or [])
    lines.extend(['', 'ADVERTENCIAS', '-' * 58])
    if warnings:
        for item in warnings:
            lines.append(f'- {item}')
    else:
        lines.append('(sin advertencias)')

    recommendations = list(diag.get('recommendations') or [])
    lines.extend(['', 'RECOMENDACIONES', '-' * 58])
    if recommendations:
        for item in recommendations:
            lines.append(f'- {item}')
    else:
        lines.append('(sin recomendaciones)')

    ready = bool(diag.get('ready_for_multi_pc'))
    lines.extend(['', f"RESULTADO GENERAL: {'LISTO PARA MULTI-PC' if ready else 'NO LISTO / CON OBSERVACIONES'}"])
    return '\n'.join(lines).strip() + '\n'


def export_connection_profile(config: BackendConfig | dict[str, Any] | None, output_path: str) -> str:
    profile = {
        'profile_type': 'gestion4_backend_connection',
        'version': 1,
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'app': 'PROGRAMA GESTION 4',
        'connection': exportable_backend_config(config),
    }
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as fh:
        json.dump(profile, fh, ensure_ascii=False, indent=2)
    return output_path


def import_connection_profile(input_path: str) -> dict[str, Any]:
    with open(input_path, 'r', encoding='utf-8') as fh:
        raw = json.load(fh)
    payload = raw.get('connection') if isinstance(raw, dict) and isinstance(raw.get('connection'), dict) else raw
    cfg_obj = BackendConfig.from_dict(payload if isinstance(payload, dict) else {})
    return {
        'profile_type': str((raw or {}).get('profile_type') or 'raw_json'),
        'version': int((raw or {}).get('version') or 1),
        'generated_at': str((raw or {}).get('generated_at') or ''),
        'config': exportable_backend_config(cfg_obj),
    }


DEFAULT_LISTAS = []
DEFAULT_PRODUCTOS = {"_meta": {"next_id": 1, "next_codigo": 1}, "items": [], "rubros": [], "unidades": ["UNIDAD"]}
DEFAULT_STOCK_MOVIMIENTOS = {"_meta": {"next_id": 1}, "movs": []}
DEFAULT_CLIENTES = []
DEFAULT_PROVEEDORES = {"_meta": {"next_doc": 1, "next_pago": 1}, "proveedores": [], "data": {}}
DEFAULT_RESUMENES = {"_meta": {"next_stmt_num": 1, "next_item_id": 1}, "clientes": {}}
DEFAULT_RECIBOS = {"_meta": {"next_num": 1}, "clientes": {}}
DEFAULT_REMITOS = {"_meta": {"next_id": 1, "next_num": 1}, "items": []}
DEFAULT_ORDENES_SERVICIO = {"_meta": {"next_num": 1, "version": 1}, "items": []}
DEFAULT_FACTURAS = {"_meta": {"next_num": 1}, "clientes": {}, "consumidor_final": []}
DEFAULT_CAJA = {"_meta": {"next_id": 1}, "movs": []}
DEFAULT_COMPRAS = {"_meta": {"next_id": 1, "next_pedido": 1}, "items": []}
DEFAULT_USUARIOS = {"_meta": {"next_id": 1}, "items": []}
DEFAULT_ROLES = {"_meta": {"next_id": 1}, "items": []}
DEFAULT_AUDITORIA_USUARIOS = {"_meta": {"next_id": 1}, "items": []}
DEFAULT_SEGURIDAD_OPERATIVA = {"_meta": {"version": 1}, "policy": {"max_intentos_fallidos": 5, "minutos_bloqueo": 15, "minutos_inactividad": 0, "confirmar_operaciones_sensibles": True}, "users": {}}
DEFAULT_ARCHIVOS_GENERADOS = {"_meta": {"next_id": 1, "version": 1}, "items": []}
DEFAULT_SINCRONIZACION_OPERATIVA = {"_meta": {"version": 1}, "dominios": {}}
DEFAULT_COLLECTIONS: dict[str, Any] = {
    "listas": DEFAULT_LISTAS,
    "productos": DEFAULT_PRODUCTOS,
    "stock_movimientos": DEFAULT_STOCK_MOVIMIENTOS,
    "clientes": DEFAULT_CLIENTES,
    "proveedores": DEFAULT_PROVEEDORES,
    "resumenes": DEFAULT_RESUMENES,
    "recibos": DEFAULT_RECIBOS,
    "remitos": DEFAULT_REMITOS,
    "ordenes_servicio": DEFAULT_ORDENES_SERVICIO,
    "facturas": DEFAULT_FACTURAS,
    "caja": DEFAULT_CAJA,
    "compras": DEFAULT_COMPRAS,
    "usuarios": DEFAULT_USUARIOS,
    "roles": DEFAULT_ROLES,
    "auditoria_usuarios": DEFAULT_AUDITORIA_USUARIOS,
    "seguridad_operativa": DEFAULT_SEGURIDAD_OPERATIVA,
    "archivos_generados": DEFAULT_ARCHIVOS_GENERADOS,
    "sincronizacion_operativa": DEFAULT_SINCRONIZACION_OPERATIVA,
}


_COLLECTION_RULES: dict[str, dict[str, Any]] = {
    'listas': {'kind': 'list'},
    'productos': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1, 'next_codigo': 1},
        'key_defaults': {'items': [], 'rubros': [], 'unidades': ['UNIDAD']},
    },
    'stock_movimientos': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1},
        'key_defaults': {'movs': []},
    },
    'clientes': {'kind': 'list'},
    'proveedores': {
        'kind': 'dict',
        'meta_defaults': {'next_doc': 1, 'next_pago': 1},
        'key_defaults': {'proveedores': [], 'data': {}},
    },
    'facturas': {
        'kind': 'dict',
        'meta_defaults': {'next_num': 1},
        'key_defaults': {'clientes': {}, 'consumidor_final': []},
    },
    'resumenes': {
        'kind': 'dict',
        'meta_defaults': {'next_stmt_num': 1, 'next_item_id': 1},
        'key_defaults': {'clientes': {}},
    },
    'recibos': {
        'kind': 'dict',
        'meta_defaults': {'next_num': 1},
        'key_defaults': {'clientes': {}},
    },
    'remitos': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1, 'next_num': 1},
        'key_defaults': {'items': []},
    },
    'ordenes_servicio': {
        'kind': 'dict',
        'meta_defaults': {'next_num': 1, 'version': 1},
        'key_defaults': {'items': []},
    },
    'caja': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1},
        'key_defaults': {'movs': []},
    },
    'compras': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1, 'next_pedido': 1},
        'key_defaults': {'items': []},
    },
    'usuarios': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1},
        'key_defaults': {'items': []},
    },
    'roles': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1},
        'key_defaults': {'items': []},
    },
    'auditoria_usuarios': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1},
        'key_defaults': {'items': []},
    },
    'seguridad_operativa': {
        'kind': 'dict',
        'meta_defaults': {'version': 1},
        'key_defaults': {'policy': {'max_intentos_fallidos': 5, 'minutos_bloqueo': 15, 'minutos_inactividad': 0, 'confirmar_operaciones_sensibles': True}, 'users': {}},
    },
    'archivos_generados': {
        'kind': 'dict',
        'meta_defaults': {'next_id': 1, 'version': 1},
        'key_defaults': {'items': []},
    },
    'sincronizacion_operativa': {
        'kind': 'dict',
        'meta_defaults': {'version': 1},
        'key_defaults': {'dominios': {}},
    },
}

_COLLECTION_SHAPED_DEFAULTS: dict[str, Any] = {
    'listas': DEFAULT_LISTAS,
    'productos': DEFAULT_PRODUCTOS,
    'stock_movimientos': DEFAULT_STOCK_MOVIMIENTOS,
    'clientes': DEFAULT_CLIENTES,
    'proveedores': DEFAULT_PROVEEDORES,
    'facturas': DEFAULT_FACTURAS,
    'resumenes': DEFAULT_RESUMENES,
    'recibos': DEFAULT_RECIBOS,
    'remitos': DEFAULT_REMITOS,
    'ordenes_servicio': DEFAULT_ORDENES_SERVICIO,
    'caja': DEFAULT_CAJA,
    'compras': DEFAULT_COMPRAS,
    'usuarios': DEFAULT_USUARIOS,
    'roles': DEFAULT_ROLES,
    'auditoria_usuarios': DEFAULT_AUDITORIA_USUARIOS,
    'seguridad_operativa': DEFAULT_SEGURIDAD_OPERATIVA,
    'archivos_generados': DEFAULT_ARCHIVOS_GENERADOS,
    'sincronizacion_operativa': DEFAULT_SINCRONIZACION_OPERATIVA,
}

_REPO_COLLECTION_METHODS: tuple[str, ...] = tuple(_COLLECTION_SHAPED_DEFAULTS.keys())
DEFAULT_COLLECTION_PAYLOADS = _COLLECTION_SHAPED_DEFAULTS


def _is_client_patch_payload(data: Any) -> bool:
    return isinstance(data, dict) and str(data.get('__op__') or '').strip().lower() == 'client_patch'


def _default_payload_for_collection(name: str) -> Any:
    base = DEFAULT_COLLECTIONS.get(name, [] if name in ('listas', 'clientes') else {})
    return copy.deepcopy(base)


def _shape_collection_payload(name: str, data: Any, *, allow_patch: bool = True) -> Any:
    if allow_patch and _is_client_patch_payload(data):
        return dict(data or {})

    rule = _COLLECTION_RULES.get(name)
    if not rule:
        return data

    if rule.get('kind') == 'list':
        return list(data or [])

    payload = dict(data or {}) if isinstance(data, dict) else {}
    meta_defaults = dict(rule.get('meta_defaults') or {})
    if meta_defaults:
        meta = payload.setdefault('_meta', {})
        if not isinstance(meta, dict):
            meta = {}
            payload['_meta'] = meta
        for key, value in meta_defaults.items():
            meta.setdefault(key, copy.deepcopy(value))

    for key, value in dict(rule.get('key_defaults') or {}).items():
        payload.setdefault(key, copy.deepcopy(value))
    return payload


def _normalize_collection_payload(name: str, data: Any) -> Any:
    return _shape_collection_payload(name, data, allow_patch=True)


_RUNTIME_SYNC_LIST_COLLECTIONS = {'clientes', 'listas'}
_COLLECTION_DEFAULT_FACTORIES = {
    name: (lambda payload, _name=name: _shape_collection_payload(_name, payload, allow_patch=False))
    for name in _COLLECTION_RULES
}
_LEGACY_SYNC_METHODS = {
    'caja': '_sync_caja_excel',
    'clientes': '_sync_clientes_excel',
    'proveedores': '_sync_proveedores_excel',
    'compras': '_sync_compras_excel',
}


def _normalize_collection_payload(name: str, data: Any) -> Any:
    if _is_client_patch_payload(data):
        return dict(data or {})
    if name in _RUNTIME_SYNC_LIST_COLLECTIONS:
        return list(data or [])
    factory = _COLLECTION_DEFAULT_FACTORIES.get(name)
    if factory is None:
        return data
    payload = dict(data or {})
    factory(payload)
    return payload



def _sync_runtime_collections(app, payloads: dict[str, Any]) -> None:
    for name, data in (payloads or {}).items():
        try:
            if _is_client_patch_payload(data):
                continue
            current = getattr(app, name, None)
            if current is data:
                continue
            if name in _RUNTIME_SYNC_LIST_COLLECTIONS:
                setattr(app, name, list(data or []))
            else:
                setattr(app, name, data)
        except Exception:
            pass



def _sync_legacy_exports(app, payloads: dict[str, Any], backend_mode: str) -> None:
    for name, method_name in _LEGACY_SYNC_METHODS.items():
        if name not in (payloads or {}):
            continue
        if name == 'caja' and backend_mode == 'postgres':
            continue
        try:
            method = getattr(app, method_name, None)
            if callable(method):
                method()
        except Exception:
            pass



# === PRO_15 Paso 15F: reload selectivo y refresco UI por coleccion ===


def _normalize_collection_names(names: Any) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for raw in list(names or []):
        name = str(raw or '').strip()
        if not name or name in seen or name not in DEFAULT_COLLECTION_PAYLOADS:
            continue
        seen.add(name)
        out.append(name)
    return out


def _expand_reload_collections(names: Any) -> list[str]:
    base = _normalize_collection_names(names)
    if not base:
        return []
    expanded = list(base)
    for name in list(base):
        if name == 'usuarios' and 'roles' not in expanded:
            expanded.append('roles')
        if name == 'roles' and 'usuarios' not in expanded:
            expanded.append('usuarios')
        if name == 'proveedores' and 'compras' not in expanded:
            expanded.append('compras')
        if name == 'productos' and 'stock_movimientos' not in expanded:
            expanded.append('stock_movimientos')
        if name == 'stock_movimientos' and 'productos' not in expanded:
            expanded.append('productos')
    return _normalize_collection_names(expanded)


def _apply_collection_to_app(app, name: str, payload: Any) -> None:
    if name == 'listas':
        app.listas = payload
    elif name == 'productos':
        app.productos = payload
    elif name == 'stock_movimientos':
        app.stock_movimientos = payload
    elif name == 'clientes':
        app.clientes = payload
    elif name == 'resumenes':
        app.resumenes = payload
    elif name == 'recibos':
        app.recibos = payload
    elif name == 'remitos':
        app.remitos = payload
    elif name == 'ordenes_servicio':
        app.ordenes_servicio = payload
    elif name == 'facturas':
        app.facturas = payload
    elif name == 'caja':
        app.caja = payload
    elif name == 'compras':
        app.compras = payload
    elif name == 'proveedores':
        app.provdb = payload
        app.proveedores = payload.get('proveedores', []) if isinstance(payload, dict) else []
    elif name == 'usuarios':
        app.usuarios = payload
    elif name == 'roles':
        app.roles = payload
    elif name == 'auditoria_usuarios':
        app.auditoria_usuarios = payload
    elif name == 'seguridad_operativa':
        app.seguridad_operativa = payload
    elif name == 'escalabilidad_operativa':
        app.escalabilidad_operativa = payload
    elif name == 'archivos_generados':
        app.archivos_generados = payload
    elif name == 'sincronizacion_operativa':
        app.sincronizacion_operativa = payload


def _collections_refresh_plan() -> dict[str, list[str]]:
    return {
        'listas': ['_render_listas_tabs', '_listas_on_change_tab'],
        'productos': ['_productos_refrescar', '_pro14g_stock_refrescar_vistas_multi_pc'],
        'stock_movimientos': ['_pro14g_stock_refrescar_vistas_multi_pc'],
        'clientes': ['_cli_refrescar_tabla', '_refresh_client_combos', '_res_refrescar_combo_clientes', '_rec_refrescar_combo_clientes', '_rec_refrescar_visual_multi_pc', '_res_refresh_all', '_fac_refrescar_visual_multi_pc'],
        'resumenes': ['_res_refresh_all', '_rec_refrescar_visual_multi_pc'],
        'recibos': ['_rec_refrescar_visual_multi_pc', '_res_refresh_all'],
        'remitos': ['_rem_refrescar_combo_clientes', '_rem_refrescar_lista_hist_clientes', '_rem_hist_refrescar'],
        'ordenes_servicio': ['_os_hist_refresh'],
        'facturas': ['_fac_refrescar_visual_multi_pc'],
        'caja': ['_caja_refrescar'],
        'compras': ['_compras_refrescar', '_cp_refrescar_proveedores_combo', '_cp_refrescar'],
        'proveedores': ['_prov_refrescar_lista', '_prov_refrescar_detalle', '_cp_refrescar_proveedores_combo', '_cp_refrescar', '_compras_refrescar'],
        'usuarios': ['_pro11a_refrescar_grilla', '_pro11a_refrescar_titulo', '_pro11b_aplicar_permisos_ui'],
        'roles': ['_pro11b_refrescar_grilla_roles', '_pro11b_rebuild_data_menu', '_pro11b_aplicar_permisos_ui'],
        'auditoria_usuarios': ['_pro11c_refrescar_grilla'],
        'seguridad_operativa': ['_pro11d_refrescar_panel', '_pro11b_aplicar_permisos_ui'],
        'escalabilidad_operativa': ['_pro11f_refrescar_panel'],
        'archivos_generados': ['_pro14d_refrescar_archivos_comunes_panel'],
        'sincronizacion_operativa': ['_pro12f_refrescar_panel'],
    }


def _compute_refresh_functions(changed_names: list[str], *, full: bool = False) -> list[str]:
    if full:
        return [
            '_productos_refrescar', '_render_listas_tabs', '_listas_on_change_tab', '_cli_refrescar_tabla', '_refresh_client_combos',
            '_res_refrescar_combo_clientes', '_rec_refrescar_combo_clientes', '_rec_refrescar_visual_multi_pc', '_res_refresh_all',
            '_rem_refrescar_combo_clientes', '_rem_refrescar_lista_hist_clientes', '_rem_hist_refrescar',
            '_cp_refrescar_proveedores_combo', '_cp_refrescar', '_prov_refrescar_lista', '_prov_refrescar_detalle', '_cheques_refrescar', '_caja_refrescar', '_compras_refrescar',
            '_fac_refrescar_visual_multi_pc', '_pro14g_stock_refrescar_vistas_multi_pc', '_pro11a_refrescar_grilla', '_pro11b_refrescar_grilla_roles', '_pro11c_refrescar_grilla',
            '_pro11d_refrescar_panel', '_pro11e_refrescar_panel', '_pro11f_refrescar_panel', '_pro12f_refrescar_panel', '_pro14d_refrescar_archivos_comunes_panel',
            '_pro11a_refrescar_titulo', '_pro11b_rebuild_data_menu', '_pro11b_aplicar_permisos_ui',
        ]
    plan = _collections_refresh_plan()
    ordered: list[str] = []
    seen: set[str] = set()
    if any(name in changed_names for name in ('usuarios', 'roles')):
        seen.add('_pro11a_cargar_usuarios')
        ordered.append('_pro11a_cargar_usuarios')
    for name in list(changed_names or []):
        for fn_name in plan.get(name, []):
            if fn_name not in seen:
                seen.add(fn_name)
                ordered.append(fn_name)
    return ordered


def _reload_runtime_security_user(app, current_user_before: dict[str, Any]) -> None:
    if callable(getattr(app, '_pro11a_cargar_usuarios', None)):
        try:
            app._pro11a_cargar_usuarios()
        except Exception:
            pass
    try:
        from gv_core_users import find_user, save_session
        refreshed_current = None
        current_id = int(current_user_before.get('id') or 0)
        current_usuario = str(current_user_before.get('usuario') or '').strip()
        if current_id > 0:
            refreshed_current = find_user(getattr(app, 'usuarios', None), user_id=current_id)
        if refreshed_current is None and current_usuario:
            refreshed_current = find_user(getattr(app, 'usuarios', None), usuario=current_usuario)
        if isinstance(refreshed_current, dict) and refreshed_current:
            app.usuario_actual = refreshed_current
            try:
                save_session(refreshed_current)
            except Exception:
                pass
    except Exception:
        pass


def _post_reload_light_adjustments(app, changed_names: list[str], *, full: bool = False) -> None:
    changed = set(changed_names or [])
    if full or 'clientes' in changed:
        try:
            app.clientes = app._clientes_ordenados()
        except Exception:
            pass
    if full or 'proveedores' in changed:
        try:
            app.proveedores = app._proveedores_ordenados()
            if isinstance(getattr(app, 'provdb', None), dict):
                app.provdb['proveedores'] = app.proveedores
        except Exception:
            pass
    try:
        if any(name in changed for name in ('compras', 'proveedores')) or full:
            if hasattr(app, 'compras_prov_filtro_combo') and callable(getattr(app, '_compras_rep_proveedores_vals', None)):
                app.compras_prov_filtro_combo['values'] = ['Todos'] + list(app._compras_rep_proveedores_vals())
            if hasattr(app, 'compras_rep_proveedor_combo') and callable(getattr(app, '_compras_rep_proveedores_vals', None)):
                app.compras_rep_proveedor_combo['values'] = app._compras_rep_proveedores_vals()
            if hasattr(app, 'compras_rep_rubro_combo') and callable(getattr(app, '_compras_rep_rubros_vals', None)):
                app.compras_rep_rubro_combo['values'] = app._compras_rep_rubros_vals()
            if callable(getattr(app, '_compras_rep_generar', None)) and getattr(app, '_compras_rep_win', None) is not None:
                app._compras_rep_generar(True)
    except Exception:
        pass

def _can_use_postgres_native_batch(backend: 'DataBackend', payloads: dict[str, Any]) -> bool:
    if backend.mode != 'postgres' or not payloads:
        return False
    try:
        backend.ensure_runtime()
        first_repo = backend.repositories.get(next(iter(payloads.keys())))
        return isinstance(first_repo, PostgresRepository)
    except Exception:
        return False


def _collect_local_snapshots(backend: 'DataBackend', payloads: dict[str, Any]) -> dict[str, Any]:
    snapshots: dict[str, Any] = {}
    for name in payloads:
        default = DEFAULT_COLLECTIONS.get(name, [] if name in ('listas', 'clientes') else {})
        snapshots[name] = copy.deepcopy(backend.load_collection_fresh(name, default))
    return snapshots


def _rollback_local_snapshots(backend: 'DataBackend', snapshots: dict[str, Any]) -> None:
    for name, old_data in (snapshots or {}).items():
        try:
            backend.save_collection(name, old_data)
        except Exception:
            pass


def _save_many_postgres_native(backend: 'DataBackend', payloads: dict[str, Any], saved: list[str]) -> None:
    backend.ensure_runtime()
    first_repo = backend.repositories.get(next(iter(payloads.keys())))
    first_repo.ensure_storage()
    conn = first_repo._connect()
    try:
        cur = conn.cursor()
        try:
            try:
                cur.execute("set local lock_timeout = '3000ms'")
                cur.execute("set local statement_timeout = '15000ms'")
            except Exception:
                pass
            cache_updates: dict[str, Any] = {}
            for name, data in payloads.items():
                try:
                    extra = ''
                    if _is_client_patch_payload(data):
                        extra = f" | patch={str(data.get('client_key') or '')}"
                    log_event('RECIBOS_TRACE', 'backend.save_many::coleccion', detalle=f'{name} | tipo={type(data).__name__}{extra}')
                except Exception:
                    pass
                repo = backend.repositories.get(name)
                if _is_client_patch_payload(data):
                    _pg_apply_client_patch(cur, repo, name, data)
                    cache_updates[name] = None
                else:
                    prepared = _sanitize_for_json(data)
                    payload = json.dumps(prepared, ensure_ascii=False, allow_nan=False)
                    sql = f"""
                    insert into {repo._qualified_table} (collection_name, payload, updated_at)
                    values (%s, %s::jsonb, now())
                    on conflict (collection_name)
                    do update set payload = excluded.payload, updated_at = now()
                    """
                    cur.execute(sql, (name, payload))
                    cache_updates[name] = prepared
                saved.append(name)
            conn.commit()
            for name, prepared in cache_updates.items():
                repo = backend.repositories.get(name)
                if prepared is None:
                    try:
                        fresh = backend.load_collection_fresh(name, _default_payload_for_collection(name), share_cached=True)
                        if hasattr(repo, '_cache_store'):
                            repo._cache_store(fresh, '')
                    except Exception:
                        pass
                elif hasattr(repo, '_cache_store'):
                    try:
                        repo._cache_store(prepared, '')
                    except Exception:
                        pass
        finally:
            try:
                cur.close()
            except Exception:
                pass
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        try:
            conn.close()
        except Exception:
            pass



def _pg_apply_client_patch(cur, repo: PostgresRepository, name: str, patch: dict[str, Any]) -> None:
    base_payload = json.dumps(_sanitize_for_json(_default_payload_for_collection(name)), ensure_ascii=False, allow_nan=False)
    cur.execute(
        f"""
        insert into {repo._qualified_table} (collection_name, payload, updated_at)
        values (%s, %s::jsonb, now())
        on conflict (collection_name) do nothing
        """,
        (name, base_payload),
    )
    payload_expr = 'coalesce(payload, %s::jsonb)'
    params: list[Any] = [base_payload]

    meta = patch.get('_meta')
    if meta is not None:
        meta_json = json.dumps(_sanitize_for_json(meta), ensure_ascii=False, allow_nan=False)
        payload_expr = f"jsonb_set({payload_expr}, %s::text[], %s::jsonb, true)"
        params.extend([['_meta'], meta_json])

    client_key = str(patch.get('client_key') or '').strip()
    if client_key:
        client_json = json.dumps(_sanitize_for_json(patch.get('client_value')), ensure_ascii=False, allow_nan=False)
        payload_expr = f"jsonb_set({payload_expr}, %s::text[], %s::jsonb, true)"
        params.extend([['clientes', client_key], client_json])

    sql = f"update {repo._qualified_table} set payload = {payload_expr}, updated_at = now() where collection_name = %s"
    params.append(name)
    cur.execute(sql, tuple(params))


class DataBackend:
    def __init__(self, config_path: str = ARCHIVO_DATA_BACKEND, file_map: dict[str, str] | None = None):
        self.config_path = config_path
        self.file_map = file_map or build_default_file_map()
        self.config = load_backend_config(config_path)
        self.configured_mode = self.config.mode
        self.mode = "local_json"
        self.runtime_error = ""
        self.repositories: RepositoryRegistry | None = None
        self._init_repositories()

    def _init_repositories(self) -> None:
        self.config = load_backend_config(self.config_path)
        self.configured_mode = self.config.mode
        self.runtime_error = ""
        if str(self.config.mode).strip().lower() == "postgres":
            try:
                # V119UU2: prechequeo TCP corto. Si el servidor/host no responde,
                # no dejamos que psycopg/DDL congele la splash: caemos a local_json
                # como ya hacía el backend ante errores, pero mucho más rápido.
                try:
                    _ok_tcp, _tcp_msg = _v119uu2_postgres_tcp_precheck(self.config, timeout=1.5)
                    if not _ok_tcp:
                        raise TimeoutError(f"PostgreSQL no responde rápido ({_tcp_msg})")
                except Exception as _tcp_exc:
                    raise _tcp_exc
                self.repositories = RepositoryRegistry(
                    self.file_map,
                    mode="postgres",
                    postgres_config=asdict(self.config),
                )
                self.repositories.ensure_files()
                self.mode = "postgres"
                return
            except Exception as exc:
                self.runtime_error = f"{type(exc).__name__}: {exc}"
                try:
                    log_exception("DATOS", "DATA_BACKEND_POSTGRES_FALLBACK", exc, detalle="Se vuelve a local_json")
                except Exception:
                    pass
        self.repositories = RepositoryRegistry(self.file_map, mode="local_json")
        self.repositories.ensure_files()
        self.mode = "local_json"

    def ensure_runtime(self) -> None:
        if not os.path.exists(self.config_path):
            save_backend_config(self.config, self.config_path)
        if self.repositories is None:
            self._init_repositories()
        # En PostgreSQL, ensure_files()/ensure_storage() ejecuta DDL.
        # Repetirlo en cada acceso no solo es costoso: dentro de una transacción
        # agrupada puede bloquear contra la propia conexión del guardado.
        if self.mode != "postgres":
            self.repositories.ensure_files()

    def refresh(self) -> None:
        self.file_map = build_default_file_map()
        self._init_repositories()

    def status(self) -> dict[str, Any]:
        # V119US2: el status se consulta durante el arranque. En PostgreSQL, contar
        # todas las colecciones obligaba a leer payloads y podía dejar la splash en
        # "Preparando entorno". Usamos inventario liviano; los conteos reales se
        # cargan cuando los módulos leen sus datos.
        include_counts = not (getattr(self, 'mode', '') == 'postgres')
        inventory = self.repositories.inventory(include_counts=include_counts) if self.repositories else {}
        return {
            "mode": self.mode,
            "configured_mode": self.configured_mode,
            "config_path": self.config_path,
            "postgres_driver": detect_postgres_driver(),
            "runtime_error": self.runtime_error,
            "collections": inventory,
            "dsn_preview": {
                "host": self.config.host,
                "port": self.config.port,
                "dbname": self.config.dbname,
                "user": self.config.user,
                "schema": self.config.schema,
                "sslmode": self.config.sslmode,
            },
        }

    def explain_status(self) -> list[str]:
        st = self.status()
        counts = ", ".join(f"{k}:{v.get('count', 0)}" for k, v in st.get("collections", {}).items())
        lines = [
            f"Modo configurado: {st.get('configured_mode', 'local_json')}",
            f"Modo activo: {st.get('mode', 'local_json')}",
            f"Config backend: {st.get('config_path', '')}",
            f"Driver PostgreSQL detectado: {st.get('postgres_driver') or 'no instalado'}",
            f"Error runtime: {st.get('runtime_error') or '(sin error)'}",
            f"Colecciones: {counts}",
        ]
        try:
            mp = analyze_multi_pc_target(self.config)
            lines.extend([
                f"Host multi-PC: {'OK' if mp.get('host_multi_pc_ok') else 'OBSERVADO'}",
                f"Resumen host: {mp.get('summary', '')}",
            ])
        except Exception as exc:
            lines.append(f"Diagnóstico multi-PC: no disponible ({type(exc).__name__}: {exc})")
        return lines

    def save_config(self, **kwargs) -> str:
        data = asdict(self.config)
        data.update(kwargs or {})
        try:
            from gv_core_deploy import backup_backend_config_file
            backup_backend_config_file(self.config_path)
        except Exception:
            pass
        self.config = BackendConfig.from_dict(data)
        path = save_backend_config(self.config, self.config_path)
        self.refresh()
        return path

    def test_connection(self) -> tuple[bool, str]:
        ok, msg = test_postgres_connection(self.config)
        try:
            log_event("DATOS", "Prueba de conexión PostgreSQL", detalle=f"Resultado={'OK' if ok else 'ERROR'} | {msg}")
        except Exception:
            pass
        return ok, msg

    def diagnose_multi_pc_connection(self) -> dict[str, Any]:
        diag = analyze_multi_pc_target(self.config)
        checks = [
            {
                'name': 'Modo backend central',
                'ok': str(diag.get('mode') or '').strip().lower() == 'postgres',
                'detail': 'PostgreSQL central requerido para varias PCs' if str(diag.get('mode') or '').strip().lower() != 'postgres' else 'Modo postgres configurado',
            },
            {
                'name': 'Host apto para varias PCs',
                'ok': bool(diag.get('host_multi_pc_ok')),
                'detail': diag.get('summary', ''),
            },
            {
                'name': 'Driver PostgreSQL',
                'ok': bool(diag.get('driver')),
                'detail': diag.get('driver') or 'No instalado',
            },
        ]
        if str(diag.get('mode') or '').strip().lower() == 'postgres':
            ok_conn, msg_conn = self.test_connection()
            diag['connection_test'] = {'ok': bool(ok_conn), 'message': str(msg_conn or '')}
            checks.append({'name': 'Prueba de conexión', 'ok': bool(ok_conn), 'detail': str(msg_conn or '')})
        else:
            diag['connection_test'] = {'ok': False, 'message': 'Modo local_json: no aplica conexión central PostgreSQL.'}
        diag['checks'] = checks
        diag['ready_for_multi_pc'] = all(bool(row.get('ok')) for row in checks[:2]) and bool(diag.get('connection_test', {}).get('ok'))
        return diag

    def export_connection_profile(self, output_path: str) -> str:
        out = export_connection_profile(self.config, output_path)
        try:
            log_event('DATOS', 'Perfil de conexión exportado', detalle=out)
        except Exception:
            pass
        return out

    def import_connection_profile(self, input_path: str) -> dict[str, Any]:
        profile = import_connection_profile(input_path)
        data = dict(profile.get('config') or {})
        self.save_config(**data)
        profile['applied'] = True
        profile['config_path'] = self.config_path
        try:
            log_event('DATOS', 'Perfil de conexión importado', detalle=f"Archivo={input_path} | Host={data.get('host', '')} | Base={data.get('dbname', '')}")
        except Exception:
            pass
        return profile

    def _repo(self, name: str):
        self.ensure_runtime()
        return self.repositories.get(name)

    def save_collection(self, name: str, data: Any):
        repo = self._repo(name)
        return repo.save(data)

    def load_collection(self, name: str, default: Any = None, *, share_cached: bool = False):
        return self._repo(name).load(default, share_cached=share_cached)

    def load_collection_fresh(self, name: str, default: Any = None, *, share_cached: bool = False):
        repo = self._repo(name)
        if hasattr(repo, 'invalidate_cache'):
            try:
                repo.invalidate_cache()
            except Exception:
                pass
        return repo.load(default, share_cached=share_cached)

    def load_many(self, defaults: dict[str, Any], *, share_cached: bool = False) -> dict[str, Any]:
        self.ensure_runtime()
        if hasattr(self.repositories, 'load_many'):
            return self.repositories.load_many(defaults, share_cached=share_cached)
        return {name: self.load_collection(name, default, share_cached=share_cached) for name, default in dict(defaults or {}).items()}

    def load_many_shaped(self, names: list[str] | tuple[str, ...], *, share_cached: bool = False) -> dict[str, Any]:
        defaults = {name: _default_payload_for_collection(name) for name in names}
        raw = self.load_many(defaults, share_cached=share_cached)
        out: dict[str, Any] = {}
        for name in names:
            out[name] = _shape_collection_payload(name, raw.get(name), allow_patch=False)
        return out

    def save_many(self, payloads: dict[str, Any]) -> dict[str, Any]:
        payloads = dict(payloads or {})
        if not payloads:
            return {"saved": [], "mode": self.mode}
        try:
            log_event("RECIBOS_TRACE", "backend.save_many::inicio", detalle=f"modo={self.mode} | colecciones={','.join(sorted(payloads.keys()))}")
        except Exception:
            pass

        # En PostgreSQL ya tenemos transacción real + rollback del motor.
        # Evitamos precargar y deepcopy de colecciones grandes porque congela la UI.
        use_pg_native = _can_use_postgres_native_batch(self, payloads)
        snapshots = {} if use_pg_native else _collect_local_snapshots(self, payloads)

        saved = []
        try:
            if use_pg_native:
                # IMPORTANTE:
                # dentro de la transacción agrupada no volver a pasar por self._repo()
                # porque ensure_runtime()->ensure_files() en PostgreSQL puede abrir
                # otra conexión y ejecutar DDL, bloqueándose contra esta misma tx.
                _save_many_postgres_native(self, payloads, saved)
            else:
                for name, data in payloads.items():
                    self.save_collection(name, data)
                    saved.append(name)
            try:
                log_event("RECIBOS_TRACE", "backend.save_many::fin_ok", detalle=f"modo={self.mode} | colecciones={','.join(saved)}")
            except Exception:
                pass
            try:
                log_event("DATOS", "Guardado agrupado", detalle=f"Modo={self.mode} | Colecciones={','.join(saved)}")
            except Exception:
                pass
            return {"saved": saved, "mode": self.mode}
        except Exception as exc:
            try:
                log_event("RECIBOS_TRACE", "backend.save_many::error", detalle=f"{type(exc).__name__}: {exc}")
            except Exception:
                pass
            _rollback_local_snapshots(self, snapshots)
            try:
                log_exception("DATOS", "DATA_BACKEND_SAVE_MANY", exc, detalle=",".join(payloads.keys()))
            except Exception:
                pass
            raise

    def migrate_json_to_postgres(self, collections: list[str] | None = None, overwrite: bool = False) -> dict[str, Any]:
        targets = list(collections or self.file_map.keys())
        if str(self.config.mode).strip().lower() != "postgres":
            raise RuntimeError("Poné mode='postgres' antes de migrar")
        pg_registry = RepositoryRegistry(self.file_map, mode="postgres", postgres_config=asdict(self.config))
        pg_registry.ensure_files()
        result: dict[str, Any] = {"migrated": [], "skipped": [], "errors": []}
        for name in targets:
            path = self.file_map.get(name)
            try:
                source = _read_json(path, None)
                if source is None:
                    result["skipped"].append({"collection": name, "reason": "sin_archivo_o_json_invalido"})
                    continue
                target_repo = pg_registry.get(name)
                current = target_repo.load(None)
                current_empty = current in (None, [], {})
                if (not overwrite) and (not current_empty):
                    result["skipped"].append({"collection": name, "reason": "destino_con_datos"})
                    continue
                target_repo.save(copy.deepcopy(source))
                result["migrated"].append({"collection": name, "size": len(source) if hasattr(source, "__len__") else "n/a"})
            except Exception as exc:
                result["errors"].append({"collection": name, "error": f"{type(exc).__name__}: {exc}"})
        self.refresh()
        try:
            log_event("DATOS", "Migración JSON a PostgreSQL", detalle=json.dumps(result, ensure_ascii=False))
        except Exception:
            pass
        return result

    def validate_integrity(self, collection_names: list[str] | None = None) -> dict[str, Any]:
        names = list(collection_names or self.file_map.keys())
        checks = []
        ok = True
        defaults = {name: DEFAULT_COLLECTIONS.get(name, []) for name in names}
        datasets = self.load_many(defaults)
        for name in names:
            default = defaults.get(name, [])
            try:
                data = datasets.get(name)
                expected = "dict" if isinstance(default, dict) else "list"
                actual = type(data).__name__
                valid = isinstance(data, dict) if expected == "dict" else isinstance(data, list)
                count = len(data.keys()) if isinstance(data, dict) else len(data)
                checks.append({"collection": name, "ok": bool(valid), "expected": expected, "actual": actual, "count": count})
                ok = ok and bool(valid)
            except Exception as exc:
                checks.append({"collection": name, "ok": False, "error": f"{type(exc).__name__}: {exc}"})
                ok = False
        return {"ok": ok, "mode": self.mode, "checks": checks}

    def diagnose_backend(self) -> dict[str, Any]:
        return {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "status": self.status(),
            "integrity": self.validate_integrity(),
            "legacy_compare": self.compare_with_legacy_json(),
            "multi_pc": self.diagnose_multi_pc_connection(),
            "file_map": dict(self.file_map),
            "logs": recent_logs_snapshot(limit_files=5, tail_lines=30),
            "logs_summary": summarize_logs(limit=100),
        }

    def compare_with_legacy_json(self, collection_names: list[str] | None = None) -> dict[str, Any]:
        names = list(collection_names or self.file_map.keys())
        rows = []
        ok = True
        defaults = {name: DEFAULT_COLLECTIONS.get(name, []) for name in names}
        backend_rows = self.load_many(defaults)
        for name in names:
            path = self.file_map.get(name)
            backend_data = backend_rows.get(name)
            legacy_data = _read_json(path, None) if path else None
            row = {
                "collection": name,
                "json_path": path or "",
                "backend_type": _container_name(backend_data),
                "json_type": _container_name(legacy_data),
                "backend_count": _safe_count(backend_data),
                "json_count": _safe_count(legacy_data),
                "same_type": _container_name(backend_data) == _container_name(legacy_data),
                "same_count": _safe_count(backend_data) == _safe_count(legacy_data),
            }
            if legacy_data is None:
                row["warning"] = "JSON legacy inexistente o inválido"
            elif not row["same_type"] or not row["same_count"]:
                ok = False
            rows.append(row)
        return {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "mode": self.mode,
            "ok": ok,
            "rows": rows,
        }

    def run_health_check(self, collection_names: list[str] | None = None) -> dict[str, Any]:
        st = self.status()
        integrity = self.validate_integrity(collection_names=collection_names)
        legacy = self.compare_with_legacy_json(collection_names=collection_names)
        multi_pc = self.diagnose_multi_pc_connection()
        log_summary = summarize_logs(limit=200)
        warnings: list[str] = []
        recommendations: list[str] = []
        if st.get("runtime_error"):
            warnings.append(f"Hay un error runtime activo: {st['runtime_error']}")
        if st.get("configured_mode") != st.get("mode"):
            warnings.append("El modo activo no coincide con el configurado.")
        if st.get("configured_mode") == "postgres" and not st.get("postgres_driver"):
            warnings.append("Falta el driver PostgreSQL en Python.")
        if not integrity.get("ok"):
            recommendations.append("Corregir la integridad de las colecciones antes de seguir operando.")
        for row in legacy.get("rows", []):
            if row.get("warning"):
                warnings.append(f"{row.get('collection')}: {row.get('warning')}")
            elif not row.get("same_count"):
                recommendations.append(
                    f"Revisar {row.get('collection')}: backend={row.get('backend_count', 0)} vs json={row.get('json_count', 0)}"
                )
        if log_summary.get("files", 0) > 40:
            recommendations.append("Conviene limpiar logs viejos desde el menú Datos.")
        for item in multi_pc.get('warnings', []):
            if item not in warnings:
                warnings.append(item)
        for item in multi_pc.get('recommendations', []):
            if item not in recommendations:
                recommendations.append(item)
        return {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "ok": bool(integrity.get("ok")) and not bool(st.get("runtime_error")),
            "status": st,
            "integrity": integrity,
            "legacy_compare": legacy,
            "multi_pc": multi_pc,
            "logs_summary": log_summary,
            "warnings": warnings,
            "recommendations": recommendations,
        }

    def export_health_report(self, output_path: str | None = None) -> str:
        if not output_path:
            output_path = os.path.join(cfg.BASE_DIR, f"chequeo_backend_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        from gv_core_services import format_health_check
        data = self.run_health_check()
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as fh:
            fh.write(format_health_check(data).strip() + "\n")
        log_event("DATOS", "Chequeo backend exportado", detalle=output_path)
        return output_path

    def cleanup_logs(self, max_age_days: int = 30, keep_recent: int = 10) -> dict[str, Any]:
        result = cleanup_old_logs(max_age_days=max_age_days, keep_recent=keep_recent)
        try:
            log_event("DATOS", "Limpieza de logs", detalle=json.dumps({
                "deleted": len(result.get("deleted", [])),
                "errors": len(result.get("errors", [])),
                "max_age_days": max_age_days,
                "keep_recent": keep_recent,
            }, ensure_ascii=False))
        except Exception:
            pass
        return result

    def export_diagnostic_json(self, output_path: str | None = None) -> str:
        if not output_path:
            output_path = os.path.join(cfg.BASE_DIR, f"diagnostico_backend_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
        data = self.diagnose_backend()
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=2)
        log_event("DATOS", "Diagnóstico exportado", detalle=output_path)
        return output_path

    def export_technical_report(self, output_path: str | None = None) -> str:
        if not output_path:
            output_path = os.path.join(cfg.BASE_DIR, f"reporte_tecnico_backend_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        diag = self.diagnose_backend()
        lines = [
            "GESTOR COMERCIAL - REPORTE TÉCNICO BACKEND",
            "=" * 52,
            f"Generado: {diag.get('generated_at','')}",
            "",
            "ESTADO",
            "-" * 52,
        ]
        st = diag.get("status", {})
        lines.extend([
            f"Modo configurado: {st.get('configured_mode','')}",
            f"Modo activo: {st.get('mode','')}",
            f"Config: {st.get('config_path','')}",
            f"Driver PostgreSQL: {st.get('postgres_driver') or 'no instalado'}",
            f"Runtime error: {st.get('runtime_error') or '(sin error)'}",
            "",
            "COLECCIONES",
            "-" * 52,
        ])
        for name, info in (st.get("collections") or {}).items():
            lines.append(f"- {name}: modo={info.get('mode','')} count={info.get('count',0)} path={info.get('path','')}")
        lines.extend(["", "VALIDACIÓN DE INTEGRIDAD", "-" * 52])
        integ = diag.get("integrity", {})
        lines.append(f"Resultado general: {'OK' if integ.get('ok') else 'CON OBSERVACIONES'}")
        for row in integ.get("checks", []):
            if row.get("ok"):
                lines.append(f"- {row.get('collection')}: OK | tipo={row.get('actual')} | count={row.get('count',0)}")
            else:
                lines.append(f"- {row.get('collection')}: ERROR | {row.get('error') or ('esperado=' + str(row.get('expected')) + ' actual=' + str(row.get('actual')))}")
        lines.extend(["", "LOGS RECIENTES", "-" * 52])
        for row in diag.get("logs", []):
            lines.append(f"[{row.get('modified_at','')}] {row.get('name','')} ({row.get('size',0)} bytes)")
            tail = row.get("tail", "").strip()
            if tail:
                lines.append(tail)
            lines.append("")
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines).strip() + "\n")
        log_event("DATOS", "Reporte técnico exportado", detalle=output_path)
        return output_path

    def create_backup_zip(self, output_path: str | None = None, collection_names: list[str] | None = None) -> str:
        names = list(collection_names or self.file_map.keys())
        if not output_path:
            output_path = os.path.join(cfg.BASE_DIR, f"backup_backend_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip")
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        snapshot = {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "status": self.status(),
            "collections": {},
        }
        defaults = {name: DEFAULT_COLLECTIONS.get(name, []) for name in names}
        snapshot["collections"].update(self.load_many(defaults))
        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("backend_snapshot.json", json.dumps(snapshot, ensure_ascii=False, indent=2))
            zf.writestr("backend_report.txt", "\n".join(self.explain_status()))
        log_event("DATOS", "Backup backend creado", detalle=output_path)
        return output_path


def get_remote_update_markers(self) -> dict[str, Any]:
    self.ensure_runtime()
    if self.mode != 'postgres':
        return {
            'ok': False,
            'mode': self.mode,
            'message': 'El backend activo no es PostgreSQL.',
            'markers': {},
        }
    repo = None
    for name in self.file_map.keys():
        try:
            candidate = self._repo(name)
        except Exception:
            candidate = None
        if isinstance(candidate, PostgresRepository):
            repo = candidate
            break
    if not isinstance(repo, PostgresRepository):
        return {
            'ok': False,
            'mode': self.mode,
            'message': 'No se encontró un repositorio PostgreSQL activo.',
            'markers': {},
        }
    try:
        markers = repo.load_update_markers()
        return {
            'ok': True,
            'mode': self.mode,
            'message': f'Marcadores remotos leídos desde {repo.descriptor()}',
            'table': repo.descriptor(),
            'markers': markers,
            'generated_at': datetime.now().isoformat(timespec='seconds'),
        }
    except Exception as exc:
        try:
            log_exception('DATOS', 'DATA_BACKEND_REMOTE_MARKERS', exc)
        except Exception:
            pass
        return {
            'ok': False,
            'mode': self.mode,
            'message': f'{type(exc).__name__}: {exc}',
            'markers': {},
        }

    def run_postgres_maintenance(self) -> tuple[bool, str]:
        if self.mode != "postgres":
            return False, "El backend activo no está en modo postgres."
        repo = None
        for name in self.file_map.keys():
            repo = self._repo(name)
            if isinstance(repo, PostgresRepository):
                break
        if not isinstance(repo, PostgresRepository):
            return False, "No se encontró un repositorio PostgreSQL activo."
        try:
            conn = repo._connect()
            try:
                try:
                    conn.autocommit = True
                except Exception:
                    pass
                cur = conn.cursor()
                try:
                    cur.execute(f"VACUUM ANALYZE {repo._qualified_table}")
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
            msg = f"Mantenimiento ejecutado sobre {repo._qualified_table}"
            log_event("DATOS", "Mantenimiento PostgreSQL", detalle=msg)
            return True, msg
        except Exception as exc:
            log_exception("DATOS", "DATA_BACKEND_MAINTENANCE", exc)
            return False, f"{type(exc).__name__}: {exc}"

    def reload_app_data(self, app, changed_names: Any = None) -> None:
        # V119UB: changed_names se acepta por compatibilidad con sincronización selectiva,
        # pero la recarga segura sigue siendo completa para garantizar coherencia multi-PC.
        current_user_before = dict(getattr(app, 'usuario_actual', {}) or {})
        self.refresh()
        app.data_backend = self
        app.listas = app._repo_load_listas()
        app.productos = app._repo_load_productos()
        app.stock_movimientos = app._repo_load_stock_movimientos()
        app.clientes = app._repo_load_clientes()
        app.resumenes = app._repo_load_resumenes()
        app.recibos = app._repo_load_recibos()
        app.remitos = app._repo_load_remitos()
        try:
            app.ordenes_servicio = app._repo_load_ordenes_servicio()
        except Exception:
            pass
        app.facturas = app._repo_load_facturas()
        app.caja = app._repo_load_caja()
        app.compras = app._repo_load_compras()
        app.provdb = app._repo_load_proveedores()
        app.proveedores = app.provdb.get("proveedores", []) if isinstance(app.provdb, dict) else []
        if hasattr(app, '_repo_load_usuarios'):
            try:
                app.usuarios = app._repo_load_usuarios()
            except Exception:
                app.usuarios = {'_meta': {'next_id': 1}, 'items': []}
        if hasattr(app, '_repo_load_roles'):
            try:
                app.roles = app._repo_load_roles()
            except Exception:
                app.roles = {'_meta': {'next_id': 1}, 'items': []}
        if hasattr(app, '_repo_load_auditoria_usuarios'):
            try:
                app.auditoria_usuarios = app._repo_load_auditoria_usuarios()
            except Exception:
                app.auditoria_usuarios = {'_meta': {'next_id': 1}, 'items': []}
        if hasattr(app, '_repo_load_seguridad_operativa'):
            try:
                app.seguridad_operativa = app._repo_load_seguridad_operativa()
            except Exception:
                app.seguridad_operativa = {'_meta': {'version': 1}, 'policy': {'max_intentos_fallidos': 5, 'minutos_bloqueo': 15, 'minutos_inactividad': 0, 'confirmar_operaciones_sensibles': True}, 'users': {}}
        if hasattr(app, '_repo_load_escalabilidad_operativa'):
            try:
                app.escalabilidad_operativa = app._repo_load_escalabilidad_operativa()
            except Exception:
                pass
        if hasattr(app, '_repo_load_archivos_generados'):
            try:
                app.archivos_generados = app._repo_load_archivos_generados()
            except Exception:
                app.archivos_generados = {'_meta': {'next_id': 1, 'version': 1}, 'items': []}
        if hasattr(app, '_repo_load_sincronizacion_operativa'):
            try:
                app.sincronizacion_operativa = app._repo_load_sincronizacion_operativa()
            except Exception:
                app.sincronizacion_operativa = {'_meta': {'version': 1}, 'dominios': {}}
        if callable(getattr(app, '_pro11a_cargar_usuarios', None)):
            try:
                app._pro11a_cargar_usuarios()
            except Exception:
                pass
        try:
            from gv_core_users import find_user, save_session
            refreshed_current = None
            current_id = int(current_user_before.get('id') or 0)
            current_usuario = str(current_user_before.get('usuario') or '').strip()
            if current_id > 0:
                refreshed_current = find_user(getattr(app, 'usuarios', None), user_id=current_id)
            if refreshed_current is None and current_usuario:
                refreshed_current = find_user(getattr(app, 'usuarios', None), usuario=current_usuario)
            if isinstance(refreshed_current, dict) and refreshed_current:
                app.usuario_actual = refreshed_current
                try:
                    save_session(refreshed_current)
                except Exception:
                    pass
        except Exception:
            pass
        try:
            app.clientes = app._clientes_ordenados()
        except Exception:
            pass
        try:
            app.proveedores = app._proveedores_ordenados()
            if isinstance(app.provdb, dict):
                app.provdb["proveedores"] = app.proveedores
        except Exception:
            pass
        for fn_name in (
            "_productos_refrescar", "_render_listas_tabs", "_listas_on_change_tab", "_cli_refrescar_tabla", "_refresh_client_combos",
            "_res_refrescar_combo_clientes", "_rec_refrescar_combo_clientes", "_rec_refrescar_visual_multi_pc", "_res_refresh_all",
            "_rem_refrescar_combo_clientes", "_rem_refrescar_lista_hist_clientes", "_rem_hist_refrescar",
            "_os_hist_refresh", "_mobile_panel_refresh",
            "_cp_refrescar_proveedores_combo", "_cp_refrescar", "_prov_refrescar_lista", "_prov_refrescar_detalle", "_cheques_refrescar", "_caja_refrescar", "_compras_refrescar",
            "_fac_refrescar_visual_multi_pc", "_pro14g_stock_refrescar_vistas_multi_pc", "_pro11a_refrescar_grilla", "_pro11b_refrescar_grilla_roles", "_pro11c_refrescar_grilla",
            "_pro11d_refrescar_panel", "_pro11e_refrescar_panel", "_pro11f_refrescar_panel", "_pro12f_refrescar_panel", "_pro14d_refrescar_archivos_comunes_panel",
            "_pro11a_refrescar_titulo", "_pro11b_rebuild_data_menu", "_pro11b_aplicar_permisos_ui",
        ):
            fn = getattr(app, fn_name, None)
            if callable(fn):
                try:
                    fn()
                except Exception:
                    pass
        try:
            if hasattr(app, 'compras_prov_filtro_combo') and callable(getattr(app, '_compras_rep_proveedores_vals', None)):
                app.compras_prov_filtro_combo["values"] = ["Todos"] + list(app._compras_rep_proveedores_vals())
            if hasattr(app, 'compras_rep_proveedor_combo') and callable(getattr(app, '_compras_rep_proveedores_vals', None)):
                app.compras_rep_proveedor_combo["values"] = app._compras_rep_proveedores_vals()
            if hasattr(app, 'compras_rep_rubro_combo') and callable(getattr(app, '_compras_rep_rubros_vals', None)):
                app.compras_rep_rubro_combo["values"] = app._compras_rep_rubros_vals()
            if callable(getattr(app, '_compras_rep_generar', None)) and getattr(app, '_compras_rep_win', None) is not None:
                app._compras_rep_generar(True)
        except Exception:
            pass
        log_event("DATOS", "Datos recargados desde backend activo", detalle=f"Modo={self.mode}")



def _databackend_get_remote_update_markers_impl(self) -> dict[str, Any]:
    self.ensure_runtime()
    if self.mode != 'postgres':
        return {
            'ok': False,
            'mode': self.mode,
            'message': 'El backend activo no es PostgreSQL.',
            'markers': {},
        }
    repo = None
    for name in self.file_map.keys():
        try:
            candidate = self._repo(name)
        except Exception:
            candidate = None
        if isinstance(candidate, PostgresRepository):
            repo = candidate
            break
    if not isinstance(repo, PostgresRepository):
        return {
            'ok': False,
            'mode': self.mode,
            'message': 'No se encontró un repositorio PostgreSQL activo.',
            'markers': {},
        }
    try:
        markers = repo.load_update_markers()
        return {
            'ok': True,
            'mode': self.mode,
            'message': f'Marcadores remotos leídos desde {repo.descriptor()}',
            'table': repo.descriptor(),
            'markers': markers,
            'generated_at': datetime.now().isoformat(timespec='seconds'),
        }
    except Exception as exc:
        try:
            log_exception('DATOS', 'DATA_BACKEND_REMOTE_MARKERS', exc)
        except Exception:
            pass
        return {
            'ok': False,
            'mode': self.mode,
            'message': f'{type(exc).__name__}: {exc}',
            'markers': {},
        }


def _databackend_run_postgres_maintenance_impl(self) -> tuple[bool, str]:
    if self.mode != "postgres":
        return False, "El backend activo no está en modo postgres."
    repo = None
    for name in self.file_map.keys():
        candidate = self._repo(name)
        if isinstance(candidate, PostgresRepository):
            repo = candidate
            break
    if not isinstance(repo, PostgresRepository):
        return False, "No se encontró un repositorio PostgreSQL activo."
    try:
        conn = repo._connect()
        try:
            try:
                conn.autocommit = True
            except Exception:
                pass
            cur = conn.cursor()
            try:
                cur.execute(f"VACUUM ANALYZE {repo._qualified_table}")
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
        msg = f"Mantenimiento ejecutado sobre {repo._qualified_table}"
        log_event("DATOS", "Mantenimiento PostgreSQL", detalle=msg)
        return True, msg
    except Exception as exc:
        log_exception("DATOS", "DATA_BACKEND_MAINTENANCE", exc)
        return False, f"{type(exc).__name__}: {exc}"


def _databackend_reload_app_data_impl(self, app, changed_names: Any = None) -> None:
    current_user_before = dict(getattr(app, 'usuario_actual', {}) or {})
    self.refresh()
    app.data_backend = self
    requested = _normalize_collection_names(changed_names)
    selective = bool(requested)
    names_to_load = _expand_reload_collections(requested) if selective else [
        'listas', 'productos', 'stock_movimientos', 'clientes', 'resumenes', 'recibos', 'remitos', 'ordenes_servicio',
        'facturas', 'caja', 'compras', 'proveedores', 'usuarios', 'roles',
        'auditoria_usuarios', 'seguridad_operativa', 'archivos_generados', 'sincronizacion_operativa', 'escalabilidad_operativa',
    ]
    bundle = self.load_many_shaped([name for name in names_to_load if name != 'escalabilidad_operativa'], share_cached=True)
    if 'escalabilidad_operativa' in names_to_load:
        try:
            bundle['escalabilidad_operativa'] = self.load_collection('escalabilidad_operativa', {}, share_cached=True)
        except Exception:
            pass
    for name in names_to_load:
        if name in bundle:
            try:
                _apply_collection_to_app(app, name, bundle.get(name))
            except Exception:
                pass
    if not selective or any(name in names_to_load for name in ('usuarios', 'roles')):
        _reload_runtime_security_user(app, current_user_before)
    _post_reload_light_adjustments(app, names_to_load, full=not selective)
    for fn_name in _compute_refresh_functions(names_to_load, full=not selective):
        fn = getattr(app, fn_name, None)
        if callable(fn):
            try:
                fn()
            except Exception:
                pass
    try:
        app._pro15f_last_reload_names = list(names_to_load)
        app._pro15f_last_reload_mode = 'selectivo' if selective else 'completo'
    except Exception:
        pass
    detalle_extra = f" | Colecciones={','.join(names_to_load)}" if names_to_load else ''
    log_event('DATOS', 'Datos recargados desde backend activo', detalle=f"Modo={self.mode} | Tipo={'selectivo' if selective else 'completo'}{detalle_extra}")


DataBackend.get_remote_update_markers = _databackend_get_remote_update_markers_impl
DataBackend.run_postgres_maintenance = _databackend_run_postgres_maintenance_impl
DataBackend.reload_app_data = _databackend_reload_app_data_impl

def create_data_backend(config_path: str = ARCHIVO_DATA_BACKEND, file_map: dict[str, str] | None = None) -> DataBackend:
    backend = DataBackend(config_path=config_path, file_map=file_map)
    backend.ensure_runtime()
    return backend


def _ensure_backend_on_app(self):
    backend = getattr(self, "data_backend", None)
    if backend is None:
        backend = create_data_backend()
        self.data_backend = backend
    return backend


def _data_backend_status(self):
    return _ensure_backend_on_app(self).status()


def _data_backend_explain(self):
    return _ensure_backend_on_app(self).explain_status()


def _data_backend_save_config(self, **kwargs):
    return _ensure_backend_on_app(self).save_config(**kwargs)


def _data_backend_test_connection(self):
    return _ensure_backend_on_app(self).test_connection()


def _data_backend_migrate_json_to_postgres(self, collections=None, overwrite=False):
    backend = _ensure_backend_on_app(self)
    cols = None if collections is None else ([collections] if isinstance(collections, str) else list(collections))
    return backend.migrate_json_to_postgres(collections=cols, overwrite=overwrite)


def _data_backend_validate_integrity(self, collection_names=None):
    backend = _ensure_backend_on_app(self)
    cols = None if collection_names is None else list(collection_names)
    return backend.validate_integrity(collection_names=cols)


def _data_backend_diagnose(self):
    return _ensure_backend_on_app(self).diagnose_backend()


def _data_backend_diagnose_multi_pc(self):
    return _ensure_backend_on_app(self).diagnose_multi_pc_connection()


def _data_backend_full_health_check(self, collection_names=None):
    backend = _ensure_backend_on_app(self)
    cols = None if collection_names is None else list(collection_names)
    return backend.run_health_check(collection_names=cols)


def _data_backend_compare_legacy_json(self, collection_names=None):
    backend = _ensure_backend_on_app(self)
    cols = None if collection_names is None else list(collection_names)
    return backend.compare_with_legacy_json(collection_names=cols)


def _data_backend_export_health_report(self, output_path=None):
    return _ensure_backend_on_app(self).export_health_report(output_path)


def _data_backend_cleanup_logs(self, max_age_days=30, keep_recent=10):
    return _ensure_backend_on_app(self).cleanup_logs(max_age_days=max_age_days, keep_recent=keep_recent)


def _data_backend_export_diagnostic_json(self, output_path=None):
    return _ensure_backend_on_app(self).export_diagnostic_json(output_path)


def _data_backend_export_connection_profile(self, output_path):
    return _ensure_backend_on_app(self).export_connection_profile(output_path)


def _data_backend_import_connection_profile(self, input_path):
    return _ensure_backend_on_app(self).import_connection_profile(input_path)


def _data_backend_export_technical_report(self, output_path=None):
    return _ensure_backend_on_app(self).export_technical_report(output_path)


def _data_backend_create_backup_zip(self, output_path=None, collection_names=None):
    backend = _ensure_backend_on_app(self)
    cols = None if collection_names is None else list(collection_names)
    return backend.create_backup_zip(output_path=output_path, collection_names=cols)


def _data_backend_run_postgres_maintenance(self):
    return _ensure_backend_on_app(self).run_postgres_maintenance()

def _data_backend_remote_update_markers(self):
    return _ensure_backend_on_app(self).get_remote_update_markers()


def _data_backend_reload_app_data(self, changed_names: Any = None):
    return _ensure_backend_on_app(self).reload_app_data(self, changed_names=changed_names)


def _backend_get_repo(backend, name: str):
    backend.ensure_runtime()
    return backend.repositories.get(name)


def _repo_load_collection(self, name: str, default=None):
    return _backend_get_repo(_ensure_backend_on_app(self), name).load(default)


def _repo_save_collection(self, name: str, data):
    path = _backend_get_repo(_ensure_backend_on_app(self), name).save(data)
    try:
        size = len(data) if hasattr(data, "__len__") else "n/a"
        log_event("DATOS", f"Repositorio guardado: {name}", detalle=f"Path={path} | Registros={size}")
    except Exception:
        pass
    return path


def _repo_save_many(self, payloads: dict[str, Any]):
    backend = _ensure_backend_on_app(self)
    try:
        log_event("RECIBOS_TRACE", "_repo_save_many::inicio", detalle=f"modo={getattr(backend, 'mode', '')} | colecciones={','.join(sorted((payloads or {}).keys()))}")
    except Exception:
        pass
    payloads = dict(payloads or {})
    normalized = {name: _normalize_collection_payload(name, data) for name, data in payloads.items()}

    try:
        log_event("RECIBOS_TRACE", "_repo_save_many::antes_backend", detalle=f"colecciones={','.join(sorted(normalized.keys()))}")
    except Exception:
        pass
    result = backend.save_many(normalized)
    try:
        log_event("RECIBOS_TRACE", "_repo_save_many::despues_backend", detalle=f"guardadas={','.join(sorted(result.get('saved', [])))}")
    except Exception:
        pass

    # La app ya llega con estas estructuras mutadas en memoria.
    # Evitamos deepcopy adicional de colecciones grandes porque congela la UI.
    _sync_runtime_collections(self, normalized)

    backend_mode = str(getattr(backend, 'mode', '') or '').strip().lower()
    _sync_legacy_exports(self, normalized, backend_mode)

    try:
        log_event("DATOS", "Guardado agrupado", detalle=f"Colecciones={','.join(sorted(normalized.keys()))} | Modo={result.get('mode', '')}")
    except Exception:
        pass
    return result



def _repo_load_shaped_collection(self, name: str, default: Any = None):
    if default is None:
        default = _default_payload_for_collection(name)
    data = self._repo_load_collection(name, default)
    return _shape_collection_payload(name, data, allow_patch=False)


def _repo_save_shaped_collection(self, name: str, data: Any):
    return self._repo_save_collection(name, _shape_collection_payload(name, data, allow_patch=False))


def _make_repo_load_method(collection_name: str, default_value: Any):
    def _repo_load(self):
        return self._repo_load_shaped_collection(collection_name, default_value)
    _repo_load.__name__ = f'_repo_load_{collection_name}'
    return _repo_load


def _make_repo_save_method(collection_name: str):
    def _repo_save(self, data):
        return self._repo_save_shaped_collection(collection_name, data)
    _repo_save.__name__ = f'_repo_save_{collection_name}'
    return _repo_save


_REPO_LOAD_METHODS: dict[str, Any] = {
    name: _make_repo_load_method(name, default)
    for name, default in _COLLECTION_SHAPED_DEFAULTS.items()
}
_REPO_SAVE_METHODS: dict[str, Any] = {
    name: _make_repo_save_method(name)
    for name in _COLLECTION_SHAPED_DEFAULTS
}


def bind_data_backend_methods(app_cls):
    backend_methods = {
        '_data_backend_status': _data_backend_status,
        '_data_backend_explain': _data_backend_explain,
        '_data_backend_save_config': _data_backend_save_config,
        '_data_backend_test_connection': _data_backend_test_connection,
        '_data_backend_migrate_json_to_postgres': _data_backend_migrate_json_to_postgres,
        '_data_backend_validate_integrity': _data_backend_validate_integrity,
        '_data_backend_diagnose': _data_backend_diagnose,
        '_data_backend_diagnose_multi_pc': _data_backend_diagnose_multi_pc,
        '_data_backend_full_health_check': _data_backend_full_health_check,
        '_data_backend_compare_legacy_json': _data_backend_compare_legacy_json,
        '_data_backend_export_health_report': _data_backend_export_health_report,
        '_data_backend_cleanup_logs': _data_backend_cleanup_logs,
        '_data_backend_export_diagnostic_json': _data_backend_export_diagnostic_json,
        '_data_backend_export_connection_profile': _data_backend_export_connection_profile,
        '_data_backend_import_connection_profile': _data_backend_import_connection_profile,
        '_data_backend_export_technical_report': _data_backend_export_technical_report,
        '_data_backend_create_backup_zip': _data_backend_create_backup_zip,
        '_data_backend_run_postgres_maintenance': _data_backend_run_postgres_maintenance,
        '_data_backend_remote_update_markers': _data_backend_remote_update_markers,
        '_data_backend_reload_app_data': _data_backend_reload_app_data,
        '_data_backend_network_probe': _data_backend_network_probe,
        '_data_backend_attempt_runtime_recovery': _data_backend_attempt_runtime_recovery,
        '_data_backend_recovery_status': _data_backend_recovery_status,
        '_repo_load_collection': _repo_load_collection,
        '_repo_save_collection': _repo_save_collection,
        '_repo_load_shaped_collection': _repo_load_shaped_collection,
        '_repo_save_shaped_collection': _repo_save_shaped_collection,
        '_repo_save_many': _repo_save_many,
    }
    for attr_name, func in backend_methods.items():
        setattr(app_cls, attr_name, func)

    for collection_name in _REPO_COLLECTION_METHODS:
        setattr(app_cls, f'_repo_load_{collection_name}', _REPO_LOAD_METHODS[collection_name])
        setattr(app_cls, f'_repo_save_{collection_name}', _REPO_SAVE_METHODS[collection_name])

# === PRO_11 Paso 11D: concurrencia y bloqueos ===

_old_DataBackend_save_many_pro11d = DataBackend.save_many


def _pro11d_backend_actor(backend, scope: str = 'BACKEND_WRITE') -> dict[str, Any]:
    return {
        'owner_id': str(getattr(backend, '_concurrency_owner_id', '') or f'backend-{os.getpid()}-{id(backend)}'),
        'app_instance_id': str(getattr(backend, '_concurrency_owner_id', '') or f'backend-{os.getpid()}-{id(backend)}'),
        'pid': int(os.getpid()),
        'host': os.environ.get('COMPUTERNAME') or os.environ.get('HOSTNAME') or '',
        'usuario_id': 0,
        'usuario': '(backend)',
        'nombre': 'Backend',
        'rol': '',
        'scope': str(scope or 'BACKEND_WRITE'),
    }


DataBackend._pro11d_backend_actor = _pro11d_backend_actor


def _save_many_pro11d(self, payloads: dict[str, Any]) -> dict[str, Any]:
    if str(getattr(self, 'mode', '') or '').strip().lower() != 'local_json':
        return _old_DataBackend_save_many_pro11d(self, payloads)
    from gv_core_concurrency import acquire_lock, release_lock
    if not getattr(self, '_concurrency_owner_id', None):
        self._concurrency_owner_id = f'backend-{os.getpid()}-{id(self)}'
    actor = self._pro11d_backend_actor('BACKEND_SAVE_MANY')
    ok, meta = acquire_lock('backend_write_global', actor, timeout_seconds=20.0, stale_seconds=600, detail='save_many')
    if not ok:
        holder = str((meta or {}).get('usuario') or (meta or {}).get('host') or 'otro proceso')
        raise RuntimeError(f'El backend está bloqueado por {holder}. Reintentá en unos segundos.')
    try:
        return _old_DataBackend_save_many_pro11d(self, payloads)
    finally:
        release_lock('backend_write_global', actor.get('owner_id'))


DataBackend.save_many = _save_many_pro11d


_old_repo_save_collection_pro11d = _repo_save_collection


def _repo_save_collection_pro11d(self, name: str, data):
    backend = _ensure_backend_on_app(self)
    if str(getattr(backend, 'mode', '') or '').strip().lower() != 'local_json':
        return _old_repo_save_collection_pro11d(self, name, data)
    from gv_core_concurrency import acquire_lock, release_lock
    owner_id = str(getattr(self, '_pro11d_app_instance_id', '') or f'app-{os.getpid()}-{id(self)}')
    actor = {
        'owner_id': owner_id,
        'app_instance_id': owner_id,
        'pid': int(os.getpid()),
        'host': os.environ.get('COMPUTERNAME') or os.environ.get('HOSTNAME') or '',
        'usuario_id': int((getattr(self, 'usuario_actual', {}) or {}).get('id') or 0),
        'usuario': str((getattr(self, 'usuario_actual', {}) or {}).get('usuario') or '').strip(),
        'nombre': str((getattr(self, 'usuario_actual', {}) or {}).get('nombre') or '').strip(),
        'rol': str((getattr(self, 'usuario_actual', {}) or {}).get('rol') or '').strip(),
        'scope': 'APP_SAVE_COLLECTION',
    }
    ok, meta = acquire_lock('backend_write_global', actor, timeout_seconds=20.0, stale_seconds=600, detail=f'guardar {name}')
    if not ok:
        holder = str((meta or {}).get('usuario') or (meta or {}).get('host') or 'otro proceso')
        raise RuntimeError(f'Hay otro guardado en curso ({holder}). Reintentá en unos segundos.')
    try:
        return _old_repo_save_collection_pro11d(self, name, data)
    finally:
        release_lock('backend_write_global', owner_id)


_repo_save_collection = _repo_save_collection_pro11d


# === PRO_13 Paso 13E V105: endurecimiento de red y recuperación ===

def _pro13e_backend_now_epoch() -> float:
    try:
        import time as _time
        return float(_time.time())
    except Exception:
        return 0.0


def _pro13e_backend_iso_now() -> str:
    try:
        return datetime.now().isoformat(timespec='seconds')
    except Exception:
        return ''


def _pro13e_socket_probe(config: BackendConfig | dict[str, Any] | None = None, *, timeout_seconds: float = 2.5) -> dict[str, Any]:
    cfg_obj = config if isinstance(config, BackendConfig) else BackendConfig.from_dict(config)
    host = str(cfg_obj.host or '').strip()
    port = int(cfg_obj.port or 5432)
    try:
        timeout_val = max(0.5, min(20.0, float(timeout_seconds or 2.5)))
    except Exception:
        timeout_val = 2.5
    started = _pro13e_backend_now_epoch()
    try:
        with socket.create_connection((host, port), timeout=timeout_val):
            elapsed_ms = int(round(max(0.0, _pro13e_backend_now_epoch() - started) * 1000.0))
            return {
                'ok': True,
                'host': host,
                'port': port,
                'timeout_seconds': timeout_val,
                'latency_ms': elapsed_ms,
                'message': f'Alcance TCP correcto a {host}:{port} ({elapsed_ms} ms)',
                'generated_at': _pro13e_backend_iso_now(),
                'error_type': '',
            }
    except Exception as exc:
        elapsed_ms = int(round(max(0.0, _pro13e_backend_now_epoch() - started) * 1000.0))
        return {
            'ok': False,
            'host': host,
            'port': port,
            'timeout_seconds': timeout_val,
            'latency_ms': elapsed_ms,
            'message': f'{type(exc).__name__}: {exc}',
            'generated_at': _pro13e_backend_iso_now(),
            'error_type': type(exc).__name__,
        }


def probe_postgres_endpoint(config: BackendConfig | dict[str, Any] | None = None, *, timeout_seconds: float = 2.5) -> dict[str, Any]:
    return _pro13e_socket_probe(config, timeout_seconds=timeout_seconds)


def _pro13e_is_transient_backend_error(message: Any) -> bool:
    text = str(message or '').strip().lower()
    if not text:
        return False
    transient_tokens = (
        'timeout', 'timed out', 'could not connect', 'connection refused', 'connection reset',
        'broken pipe', 'network is unreachable', 'name or service not known', 'no route to host',
        'server closed the connection unexpectedly', 'terminating connection', 'connection not open',
        'connection timeout expired', 'operationalerror', 'connection failed', 'could not receive data from server',
    )
    return any(token in text for token in transient_tokens)


def _pro13e_backend_mark_recovery_state(self, *, state: str, message: str = '', probe: dict[str, Any] | None = None,
                                        tcp_ok: bool | None = None, db_ok: bool | None = None,
                                        recovered: bool = False, attempts_delta: int = 0) -> dict[str, Any]:
    current = dict(getattr(self, '_pro13e_recovery_state', {}) or {})
    now_epoch = _pro13e_backend_now_epoch()
    state_txt = str(state or '').strip().lower() or 'desconocido'
    if not current:
        current = {
            'state': 'estable',
            'message': '',
            'degraded_since': 0.0,
            'last_probe_at': 0.0,
            'last_probe_ok_at': 0.0,
            'last_probe_message': '',
            'last_probe_ok': None,
            'last_attempt_at': 0.0,
            'last_attempt_message': '',
            'last_recovery_at': 0.0,
            'last_recovery_message': '',
            'attempts': 0,
            'tcp_ok': None,
            'db_ok': None,
            'probe': {},
            'last_runtime_error': '',
            'transient': False,
        }
    current['state'] = state_txt
    current['message'] = str(message or '').strip()
    current['last_probe_at'] = now_epoch
    current['last_probe_message'] = current['message']
    if probe is not None:
        current['probe'] = dict(probe or {})
        current['last_probe_ok'] = bool((probe or {}).get('ok'))
    if tcp_ok is not None:
        current['tcp_ok'] = bool(tcp_ok)
    if db_ok is not None:
        current['db_ok'] = bool(db_ok)
    if attempts_delta:
        try:
            current['attempts'] = int(current.get('attempts') or 0) + int(attempts_delta)
        except Exception:
            current['attempts'] = 1
        current['last_attempt_at'] = now_epoch
        current['last_attempt_message'] = current['message']
    if state_txt in {'degradado', 'sin_alcance_tcp', 'sin_conexion_db', 'reconectando'}:
        if not current.get('degraded_since'):
            current['degraded_since'] = now_epoch
        current['last_runtime_error'] = current['message']
        current['transient'] = _pro13e_is_transient_backend_error(current['message']) or state_txt != 'estable'
    if probe is not None and bool((probe or {}).get('ok')):
        current['last_probe_ok_at'] = now_epoch
    if recovered or state_txt == 'estable':
        current['state'] = 'estable'
        current['degraded_since'] = 0.0
        current['last_probe_ok_at'] = now_epoch
        current['last_recovery_at'] = now_epoch
        current['last_recovery_message'] = current['message']
        current['last_runtime_error'] = ''
        current['transient'] = False
        if tcp_ok is None:
            current['tcp_ok'] = True
        if db_ok is None:
            current['db_ok'] = True
        current['last_probe_ok'] = True
    self._pro13e_recovery_state = current
    return dict(current)


def _pro13e_backend_recovery_status(self) -> dict[str, Any]:
    current = dict(getattr(self, '_pro13e_recovery_state', {}) or {})
    if not current:
        current = _pro13e_backend_mark_recovery_state(
            self,
            state='estable' if str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres' else 'inicial',
            message='Inicializando estado de red y recuperación.',
            tcp_ok=str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres',
            db_ok=str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres',
            recovered=str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres',
        )
    current['configured_mode'] = str(getattr(self, 'configured_mode', '') or '')
    current['active_mode'] = str(getattr(self, 'mode', '') or '')
    current['runtime_error'] = str(getattr(self, 'runtime_error', '') or '')
    current['host'] = str(getattr(getattr(self, 'config', None), 'host', '') or '')
    current['port'] = int(getattr(getattr(self, 'config', None), 'port', 5432) or 5432)
    return current


def _pro13e_backend_network_probe(self, *, timeout_seconds: float = 2.5) -> dict[str, Any]:
    probe = probe_postgres_endpoint(getattr(self, 'config', None), timeout_seconds=timeout_seconds)
    msg = str(probe.get('message') or '')
    state = 'estable' if probe.get('ok') else 'sin_alcance_tcp'
    self._pro13e_recovery_state = _pro13e_backend_mark_recovery_state(
        self,
        state=state,
        message=msg,
        probe=probe,
        tcp_ok=bool(probe.get('ok')),
        db_ok=None if not probe.get('ok') else True,
        recovered=bool(probe.get('ok')) and str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres' and not bool(getattr(self, 'runtime_error', '')),
    )
    return probe


def _pro13e_backend_attempt_runtime_recovery(self, *, timeout_seconds: float = 2.5, reload_runtime: bool = True) -> dict[str, Any]:
    configured_mode = str(getattr(self, 'configured_mode', getattr(getattr(self, 'config', None), 'mode', '')) or '').strip().lower()
    if configured_mode != 'postgres':
        return {
            'ok': False,
            'state': 'no_aplica',
            'message': 'La recuperación de red solo aplica cuando el backend configurado es PostgreSQL.',
            'probe': {},
            'recovered': False,
        }
    probe = probe_postgres_endpoint(getattr(self, 'config', None), timeout_seconds=timeout_seconds)
    if not bool(probe.get('ok')):
        state = _pro13e_backend_mark_recovery_state(
            self,
            state='sin_alcance_tcp',
            message=str(probe.get('message') or ''),
            probe=probe,
            tcp_ok=False,
            db_ok=False,
            attempts_delta=1,
        )
        self.runtime_error = str(probe.get('message') or self.runtime_error or '')
        return {
            'ok': False,
            'state': state.get('state'),
            'message': f'Sin alcance TCP al servidor PostgreSQL. {probe.get("message")}',
            'probe': probe,
            'recovered': False,
            'recovery': state,
        }
    ok_conn, msg_conn = test_postgres_connection(getattr(self, 'config', None))
    if not ok_conn:
        state = _pro13e_backend_mark_recovery_state(
            self,
            state='sin_conexion_db',
            message=str(msg_conn or ''),
            probe=probe,
            tcp_ok=True,
            db_ok=False,
            attempts_delta=1,
        )
        self.runtime_error = str(msg_conn or self.runtime_error or '')
        return {
            'ok': False,
            'state': state.get('state'),
            'message': str(msg_conn or ''),
            'probe': probe,
            'recovered': False,
            'recovery': state,
        }
    if reload_runtime:
        self.refresh()
    recovered_ok = str(getattr(self, 'mode', '') or '').strip().lower() == 'postgres' and not bool(getattr(self, 'runtime_error', ''))
    msg = str(msg_conn or 'Conexión PostgreSQL recuperada.')
    state = _pro13e_backend_mark_recovery_state(
        self,
        state='estable' if recovered_ok else 'degradado',
        message=msg if recovered_ok else (self.runtime_error or msg),
        probe=probe,
        tcp_ok=True,
        db_ok=True,
        recovered=recovered_ok,
        attempts_delta=1,
    )
    if recovered_ok:
        self.runtime_error = ''
    return {
        'ok': recovered_ok,
        'state': state.get('state'),
        'message': msg if recovered_ok else (self.runtime_error or msg),
        'probe': probe,
        'recovered': recovered_ok,
        'recovery': state,
    }


def _pro13e_backend_guard_postgres_strict(self, operation: str = 'operación') -> None:
    configured_mode = str(getattr(self, 'configured_mode', getattr(getattr(self, 'config', None), 'mode', '')) or '').strip().lower()
    active_mode = str(getattr(self, 'mode', '') or '').strip().lower()
    if configured_mode == 'postgres' and active_mode != 'postgres':
        recovery = dict(getattr(self, '_pro13e_recovery_state', {}) or {})
        detail = str(recovery.get('message') or getattr(self, 'runtime_error', '') or 'Backend PostgreSQL no disponible').strip()
        raise RuntimeError(
            f'No se puede continuar con {operation} porque la conexión central PostgreSQL no está disponible. '
            f'El modo activo quedó en {active_mode or "desconocido"}. Detalle: {detail}'
        )


DataBackend.recovery_status = _pro13e_backend_recovery_status
DataBackend.network_probe = _pro13e_backend_network_probe
DataBackend.attempt_runtime_recovery = _pro13e_backend_attempt_runtime_recovery
DataBackend.guard_postgres_strict = _pro13e_backend_guard_postgres_strict
DataBackend.mark_recovery_state = _pro13e_backend_mark_recovery_state


_old_DataBackend_status_pro13e = DataBackend.status


def _status_pro13e(self) -> dict[str, Any]:
    status = dict(_old_DataBackend_status_pro13e(self) or {})
    status['recovery'] = self.recovery_status()
    return status


DataBackend.status = _status_pro13e


_old_DataBackend_explain_status_pro13e = DataBackend.explain_status


def _explain_status_pro13e(self) -> list[str]:
    lines = list(_old_DataBackend_explain_status_pro13e(self) or [])
    try:
        rec = self.recovery_status()
        lines.extend([
            f"Estado de red/recuperación: {str(rec.get('state') or '-')}",
            f"Último mensaje de red: {str(rec.get('message') or '(sin mensaje)')}",
        ])
    except Exception:
        pass
    return lines


DataBackend.explain_status = _explain_status_pro13e


_old_DataBackend_save_many_pro13e = DataBackend.save_many


def _save_many_pro13e(self, payloads: dict[str, Any]) -> dict[str, Any]:
    self.guard_postgres_strict('el guardado agrupado')
    return _old_DataBackend_save_many_pro13e(self, payloads)


DataBackend.save_many = _save_many_pro13e


_old_repo_save_collection_pro13e = _repo_save_collection


def _repo_save_collection_pro13e(self, name: str, data):
    backend = _ensure_backend_on_app(self)
    backend.guard_postgres_strict(f'guardar la colección {name}')
    return _old_repo_save_collection_pro13e(self, name, data)


_repo_save_collection = _repo_save_collection_pro13e


def _data_backend_network_probe(self, timeout_seconds=2.5):
    return _ensure_backend_on_app(self).network_probe(timeout_seconds=timeout_seconds)


def _data_backend_attempt_runtime_recovery(self, timeout_seconds=2.5, reload_runtime=True):
    return _ensure_backend_on_app(self).attempt_runtime_recovery(timeout_seconds=timeout_seconds, reload_runtime=reload_runtime)


def _data_backend_recovery_status(self):
    return _ensure_backend_on_app(self).recovery_status()




# ====================== PRO_16 FIX V118ZZP ESTABILIDAD MARCADORES POSTGRES ======================
# Blindaje directo en DataBackend para que la detección automática multi-PC no insista contra
# PostgreSQL cuando la red/servidor está intermitente. Evita timeouts repetidos desde callbacks Tk.
try:
    import time as _v118zzp_time
except Exception:  # pragma: no cover
    _v118zzp_time = None

try:
    _v118zzp_old_get_remote_update_markers = DataBackend.get_remote_update_markers
except Exception:
    _v118zzp_old_get_remote_update_markers = None


def _v118zzp_es_error_red_backend(msg):
    text = str(msg or '').lower()
    return any(x in text for x in (
        'timeout', 'timed out', 'connection timeout', 'could not connect', 'connection refused',
        'connection reset', 'server closed', 'could not receive data', 'no route', 'network',
        'operationalerror', 'psycopg', 'postgres'
    ))


def _v118zzp_now_backend():
    try:
        return float(_v118zzp_time.time()) if _v118zzp_time is not None else 0.0
    except Exception:
        return 0.0


def _v118zzp_get_remote_update_markers_seguro(self):
    now = _v118zzp_now_backend()
    try:
        pausa_hasta = float(getattr(self, '_v118zzp_remote_markers_pause_until', 0.0) or 0.0)
    except Exception:
        pausa_hasta = 0.0
    if pausa_hasta and now and now < pausa_hasta:
        restante = int(max(1, pausa_hasta - now))
        return {
            'ok': False,
            'mode': str(getattr(self, 'mode', '') or ''),
            'message': f'Marcadores remotos pausados por timeout previo. Reintento en {restante}s.',
            'markers': {},
            'paused': True,
        }
    try:
        mode = str(getattr(self, 'mode', '') or '').strip().lower()
        if mode != 'postgres':
            if callable(_v118zzp_old_get_remote_update_markers):
                return _v118zzp_old_get_remote_update_markers(self)
            return {'ok': False, 'mode': mode, 'message': 'Backend no PostgreSQL.', 'markers': {}}

        # Prueba TCP corta: si falla, no se llama al driver PostgreSQL.
        probe_fn = getattr(self, 'network_probe', None)
        if callable(probe_fn):
            try:
                probe = probe_fn(timeout_seconds=0.8)
            except TypeError:
                probe = probe_fn()
            except Exception as exc:
                probe = {'ok': False, 'message': f'{type(exc).__name__}: {exc}'}
            if not bool((probe or {}).get('ok')):
                errores = int(getattr(self, '_v118zzp_remote_marker_errors', 0) or 0) + 1
                self._v118zzp_remote_marker_errors = errores
                if now:
                    self._v118zzp_remote_markers_pause_until = now + (180.0 if errores < 3 else 600.0)
                msg = str((probe or {}).get('message') or 'Servidor PostgreSQL no disponible en prueba rápida.').strip()
                try:
                    log_event('DATOS', 'V118ZZP_MARKERS_PAUSADOS_TCP', detalle=f'errores={errores} | {msg}')
                except Exception:
                    pass
                return {'ok': False, 'mode': mode, 'message': msg, 'markers': {}, 'network_probe': probe, 'paused': True}

        # La lectura de marcadores es una operación de fondo: usamos connect_timeout corto.
        repo = None
        for name in getattr(self, 'file_map', {}).keys():
            try:
                candidate = self._repo(name)
            except Exception:
                candidate = None
            try:
                if isinstance(candidate, PostgresRepository):
                    repo = candidate
                    break
            except Exception:
                pass
        if not isinstance(repo, PostgresRepository):
            return {'ok': False, 'mode': mode, 'message': 'No se encontró repositorio PostgreSQL activo.', 'markers': {}}

        old_timeout = None
        had_timeout = False
        try:
            old_timeout = repo.pg_config.get('connect_timeout')
            had_timeout = 'connect_timeout' in repo.pg_config
            repo.pg_config['connect_timeout'] = 1
        except Exception:
            pass
        try:
            markers = repo.load_update_markers()
        finally:
            try:
                if had_timeout:
                    repo.pg_config['connect_timeout'] = old_timeout
                else:
                    repo.pg_config.pop('connect_timeout', None)
            except Exception:
                pass
        try:
            self._v118zzp_remote_marker_errors = 0
            self._v118zzp_remote_markers_pause_until = 0.0
        except Exception:
            pass
        return {
            'ok': True,
            'mode': mode,
            'message': f'Marcadores remotos leídos desde {repo.descriptor()}',
            'table': repo.descriptor(),
            'markers': markers,
            'generated_at': datetime.now().isoformat(timespec='seconds'),
        }
    except Exception as exc:
        msg = f'{type(exc).__name__}: {exc}'
        errores = int(getattr(self, '_v118zzp_remote_marker_errors', 0) or 0) + 1
        try:
            self._v118zzp_remote_marker_errors = errores
            if now:
                self._v118zzp_remote_markers_pause_until = now + (180.0 if errores < 2 else 900.0)
        except Exception:
            pass
        # No usamos log_exception para esta operación de fondo, porque antes generaba un archivo
        # de traceback por cada timeout y seguía insistiendo. Se registra compacto y se pausa.
        try:
            log_event('DATOS', 'V118ZZP_MARKERS_TIMEOUT_PAUSADO', detalle=f'errores={errores} | {msg}')
        except Exception:
            pass
        return {'ok': False, 'mode': str(getattr(self, 'mode', '') or ''), 'message': msg, 'markers': {}, 'paused': True, 'exception_blocked': True}


try:
    if callable(_v118zzp_old_get_remote_update_markers):
        DataBackend.get_remote_update_markers = _v118zzp_get_remote_update_markers_seguro
except Exception:
    pass
