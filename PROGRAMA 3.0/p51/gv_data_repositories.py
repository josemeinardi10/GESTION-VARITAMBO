# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import math
import os
import re
import threading
from dataclasses import dataclass, field
from typing import Any

import gv_core_config as cfg
from gv_core_logs import log_exception

_IDENT_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")


_CACHE_MISS = object()


def _maybe_copy_cached(value: Any, share_cached: bool = False):
    if share_cached:
        return value
    try:
        return copy.deepcopy(value)
    except Exception:
        return value


def _deepcopy_default(default: Any | None):
    if default is None:
        default = []
    return copy.deepcopy(default)


def _same_container_type(default: Any, data: Any) -> bool:
    if isinstance(default, dict):
        return isinstance(data, dict)
    if isinstance(default, list):
        return isinstance(data, list)
    return True


def _safe_count(data: Any) -> int:
    try:
        return len(data)
    except Exception:
        return 0


def _detect_postgres_driver() -> str:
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


def _quote_ident(value: str) -> str:
    text = str(value or "").strip()
    if not _IDENT_RE.fullmatch(text):
        raise ValueError(f"Identificador SQL inválido: {value!r}")
    return '"' + text + '"'


def _sanitize_for_json(value: Any):
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
        return value
    if isinstance(value, dict):
        return {str(k): _sanitize_for_json(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_sanitize_for_json(v) for v in value]
    if isinstance(value, tuple):
        return [_sanitize_for_json(v) for v in value]
    return value


@dataclass
class JsonRepository:
    name: str
    path: str
    _cache_sig: tuple[int, int] | None = field(default=None, init=False, repr=False)
    _cache_data: Any = field(default=_CACHE_MISS, init=False, repr=False)
    _cache_count: int | None = field(default=None, init=False, repr=False)
    _lock: threading.RLock = field(default_factory=threading.RLock, init=False, repr=False)

    def ensure_file(self) -> None:
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        if not os.path.exists(self.path):
            with open(self.path, 'w', encoding='utf-8') as fh:
                json.dump([], fh, ensure_ascii=False, indent=2)

    def _file_signature(self) -> tuple[int, int] | None:
        try:
            st = os.stat(self.path)
            return int(st.st_mtime_ns), int(st.st_size)
        except Exception:
            return None

    def invalidate_cache(self) -> None:
        with self._lock:
            self._cache_sig = None
            self._cache_data = _CACHE_MISS
            self._cache_count = None

    def _cache_store(self, data: Any, signature: tuple[int, int] | None = None) -> Any:
        with self._lock:
            self._cache_data = data
            self._cache_count = _safe_count(data)
            self._cache_sig = signature
        return data

    def load_raw(self, default: Any | None = None, *, share_cached: bool = False):
        self.ensure_file()
        signature = self._file_signature()
        with self._lock:
            if signature is not None and self._cache_sig == signature and self._cache_data is not _CACHE_MISS:
                return _maybe_copy_cached(self._cache_data, share_cached=share_cached)
        try:
            with open(self.path, 'r', encoding='utf-8') as fh:
                data = json.load(fh)
            self._cache_store(data, signature)
            return _maybe_copy_cached(data, share_cached=share_cached)
        except Exception as exc:
            try:
                log_exception("DATOS", f"REPO_{self.name.upper()}_LOAD_RAW", exc, detalle=self.path)
            except Exception:
                pass
            return _deepcopy_default(default)

    def load(self, default: Any | None = None, *, share_cached: bool = False):
        data = self.load_raw(default, share_cached=share_cached)
        base_default = _deepcopy_default(default)
        if not _same_container_type(base_default, data):
            return base_default
        return data

    def save(self, data: Any) -> str:
        self.ensure_file()
        tmp = self.path + '.tmp'
        payload = _sanitize_for_json(data)
        with open(tmp, 'w', encoding='utf-8') as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
        os.replace(tmp, self.path)
        self._cache_store(payload, self._file_signature())
        return self.path

    def count(self) -> int:
        with self._lock:
            if self._cache_data is not _CACHE_MISS and self._cache_count is not None:
                return int(self._cache_count)
        return _safe_count(self.load_raw([]))

    def all(self):
        return self.load([])

    def descriptor(self) -> str:
        return self.path


@dataclass
class PostgresRepository:
    name: str
    pg_config: dict[str, Any]
    source_path: str = ""
    table_name: str = "app_collections"
    _cache_data: Any = field(default=_CACHE_MISS, init=False, repr=False)
    _cache_count: int | None = field(default=None, init=False, repr=False)
    _cache_updated_at: str = field(default='', init=False, repr=False)
    _storage_ready: bool = field(default=False, init=False, repr=False)
    _lock: threading.RLock = field(default_factory=threading.RLock, init=False, repr=False)

    def __post_init__(self):
        self.schema = str((self.pg_config or {}).get('schema') or 'public').strip() or 'public'
        self.driver = _detect_postgres_driver()
        self._schema_sql = _quote_ident(self.schema)
        self._table_sql = _quote_ident(self.table_name)
        self._qualified_table = f"{self._schema_sql}.{self._table_sql}"

    def invalidate_cache(self) -> None:
        with self._lock:
            self._cache_data = _CACHE_MISS
            self._cache_count = None
            self._cache_updated_at = ''

    def _cache_store(self, data: Any, updated_at: str = '') -> Any:
        with self._lock:
            self._cache_data = data
            self._cache_count = _safe_count(data)
            self._cache_updated_at = str(updated_at or '')
        return data

    def _connect(self):
        if not self.driver:
            raise RuntimeError("No está instalado psycopg ni psycopg2")
        try:
            _connect_timeout = int(float(
                self.pg_config.get('connect_timeout')
                or self.pg_config.get('connect_timeout_seconds')
                or self.pg_config.get('_gv_connect_timeout')
                or 3
            ))
        except Exception:
            _connect_timeout = 3
        _connect_timeout = max(1, min(_connect_timeout, 6))
        kwargs = {
            'host': self.pg_config.get('host') or '127.0.0.1',
            'port': int(self.pg_config.get('port') or 5432),
            'dbname': self.pg_config.get('dbname') or 'gestion_varitambo',
            'user': self.pg_config.get('user') or 'postgres',
            'password': self.pg_config.get('password') or '',
            'sslmode': self.pg_config.get('sslmode') or 'prefer',
            'connect_timeout': _connect_timeout,
        }
        if self.driver == 'psycopg':
            import psycopg
            return psycopg.connect(**kwargs)
        import psycopg2
        return psycopg2.connect(**kwargs)

    def _execute(self, sql: str, params: tuple[Any, ...] | list[Any] | None = None, *, fetchone: bool = False):
        params = tuple(params or ())
        conn = self._connect()
        try:
            cur = conn.cursor()
            try:
                cur.execute(sql, params)
                row = cur.fetchone() if fetchone else None
                conn.commit()
                return row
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

    def ensure_storage(self) -> None:
        with self._lock:
            if self._storage_ready:
                return
        idx_name = _quote_ident(f"{self.table_name}_updated_at_idx")
        sql = f"""
        create schema if not exists {self._schema_sql};
        create table if not exists {self._qualified_table} (
            collection_name text primary key,
            payload jsonb not null,
            updated_at timestamptz not null default now()
        );
        create index if not exists {idx_name}
            on {self._qualified_table} (updated_at);
        """
        self._execute(sql)
        with self._lock:
            self._storage_ready = True

    def load_raw(self, default: Any | None = None, *, share_cached: bool = False):
        self.ensure_storage()
        with self._lock:
            if self._cache_data is not _CACHE_MISS:
                return _maybe_copy_cached(self._cache_data, share_cached=share_cached)
        row = self._execute(
            f"select payload::text, updated_at::text from {self._qualified_table} where collection_name = %s",
            (self.name,),
            fetchone=True,
        )
        if not row:
            data = _deepcopy_default(default)
            self._cache_store(data, '')
            return _maybe_copy_cached(data, share_cached=share_cached)
        try:
            data = json.loads(row[0])
        except Exception:
            data = _deepcopy_default(default)
        self._cache_store(data, str((row or ['', ''])[1] or ''))
        return _maybe_copy_cached(data, share_cached=share_cached)

    def load(self, default: Any | None = None, *, share_cached: bool = False):
        base_default = _deepcopy_default(default)
        try:
            data = self.load_raw(base_default, share_cached=share_cached)
            if not _same_container_type(base_default, data):
                return base_default
            return data
        except Exception as exc:
            try:
                log_exception("DATOS", f"REPO_{self.name.upper()}_PG_LOAD", exc, detalle=self.descriptor())
            except Exception:
                pass
            return base_default

    def save(self, data: Any) -> str:
        self.ensure_storage()
        prepared = _sanitize_for_json(data)
        payload = json.dumps(prepared, ensure_ascii=False, allow_nan=False)
        sql = f"""
        insert into {self._qualified_table} (collection_name, payload, updated_at)
        values (%s, %s::jsonb, now())
        on conflict (collection_name)
        do update set payload = excluded.payload, updated_at = now()
        """
        try:
            self._execute(sql, (self.name, payload))
            self._cache_store(prepared, '')
        except Exception as exc:
            try:
                log_exception("DATOS", f"REPO_{self.name.upper()}_PG_SAVE", exc, detalle=self.descriptor())
            except Exception:
                pass
            raise
        return self.descriptor()

    def count(self) -> int:
        try:
            with self._lock:
                if self._cache_data is not _CACHE_MISS and self._cache_count is not None:
                    return int(self._cache_count)
            return _safe_count(self.load_raw([]))
        except Exception:
            return 0

    def all(self):
        return self.load([])

    def descriptor(self) -> str:
        return self._qualified_table

    def load_update_markers(self) -> dict[str, dict[str, Any]]:
        self.ensure_storage()
        sql = f"""
        select collection_name,
               extract(epoch from updated_at) as updated_epoch,
               updated_at::text as updated_text
        from {self._qualified_table}
        order by collection_name
        """
        conn = self._connect()
        try:
            cur = conn.cursor()
            try:
                cur.execute(sql)
                rows = cur.fetchall() or []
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
        markers: dict[str, dict[str, Any]] = {}
        for row in rows:
            try:
                name = str((row or [''])[0] or '').strip()
            except Exception:
                name = ''
            if not name:
                continue
            try:
                epoch_val = float((row or [None, 0])[1] or 0)
            except Exception:
                epoch_val = 0.0
            try:
                text_val = str((row or [None, None, ''])[2] or '').strip()
            except Exception:
                text_val = ''
            markers[name] = {
                'epoch': epoch_val,
                'updated_at': text_val,
            }
        return markers


class RepositoryRegistry:
    def __init__(self, file_map: dict[str, str], mode: str = 'local_json', postgres_config: dict[str, Any] | None = None):
        self.file_map = dict(file_map or {})
        raw_mode = str(mode or 'local_json').strip().lower()
        self.mode = 'postgres' if raw_mode in ('postgres', 'postgresql') else 'local_json'
        self.postgres_config = dict(postgres_config or {})
        self._repos = self._build_repositories()

    def _build_repositories(self):
        repos = {}
        for name, path in self.file_map.items():
            if self.mode == 'postgres':
                repos[name] = PostgresRepository(name=name, pg_config=self.postgres_config, source_path=path)
            else:
                repos[name] = JsonRepository(name=name, path=path)
        return repos

    def ensure_files(self) -> None:
        # V119UT2: arranque seguro/liviano para PostgreSQL.
        # En bases ya inicializadas, validar DDL (create schema/table/index) durante
        # la splash puede bloquear el hilo principal si PostgreSQL está lento o si hay
        # locks transitorios. Para conservar el arranque rápido, por defecto NO se
        # abre conexión ni se ejecuta DDL aquí: se marca la storage como lista y las
        # lecturas reales se hacen después, cuando cada módulo carga sus datos.
        #
        # Si alguna instalación nueva necesita forzar la creación de la tabla al
        # arrancar, puede configurar startup_ensure_storage=true en
        # data_backend_config.json.
        if self.mode == 'postgres':
            force_ensure = False
            try:
                val = (self.postgres_config or {}).get('startup_ensure_storage', False)
                if isinstance(val, str):
                    force_ensure = val.strip().lower() in ('1', 'true', 'si', 'sí', 'yes', 'on')
                else:
                    force_ensure = bool(val)
            except Exception:
                force_ensure = False

            first_pg = None
            for repo in self._repos.values():
                if isinstance(repo, PostgresRepository):
                    first_pg = repo
                    break

            if force_ensure and first_pg is not None:
                try:
                    first_pg.ensure_storage()
                except Exception:
                    # No dejamos la splash colgada ni caída por una validación inicial.
                    # La operación real de lectura/guardado volverá a intentar y logueará.
                    pass

            for repo in self._repos.values():
                if isinstance(repo, PostgresRepository):
                    try:
                        repo._storage_ready = True
                    except Exception:
                        pass
            return

        for repo in self._repos.values():
            if hasattr(repo, 'ensure_file'):
                repo.ensure_file()
            elif hasattr(repo, 'ensure_storage'):
                repo.ensure_storage()

    def invalidate(self, names: list[str] | tuple[str, ...] | set[str] | None = None) -> None:
        targets = list(names or self._repos.keys())
        for name in targets:
            repo = self._repos.get(name)
            if repo is not None and hasattr(repo, 'invalidate_cache'):
                try:
                    repo.invalidate_cache()
                except Exception:
                    pass

    def get(self, name: str):
        return self._repos[name]

    def load_many(self, defaults: dict[str, Any], *, share_cached: bool = False) -> dict[str, Any]:
        defaults = dict(defaults or {})
        if not defaults:
            return {}
        if self.mode != 'postgres':
            return {name: self._repos[name].load(defaults.get(name), share_cached=share_cached) for name in defaults.keys()}

        out: dict[str, Any] = {}
        missing: list[str] = []
        for name in defaults.keys():
            repo = self._repos.get(name)
            if not isinstance(repo, PostgresRepository):
                out[name] = _deepcopy_default(defaults.get(name))
                continue
            with repo._lock:
                if repo._cache_data is _CACHE_MISS:
                    missing.append(name)
                else:
                    out[name] = _maybe_copy_cached(repo._cache_data, share_cached=share_cached)

        if not missing:
            return out

        first_repo = self._repos.get(missing[0])
        if not isinstance(first_repo, PostgresRepository):
            for name in missing:
                out[name] = _deepcopy_default(defaults.get(name))
            return out

        try:
            first_repo.ensure_storage()
            conn = first_repo._connect()
            try:
                cur = conn.cursor()
                try:
                    cur.execute(
                        f"select collection_name, payload::text, updated_at::text from {first_repo._qualified_table} where collection_name = any(%s)",
                        (list(missing),),
                    )
                    rows = cur.fetchall() or []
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
            by_name = {str((row or [''])[0] or '').strip(): row for row in rows}
            for name in missing:
                repo = self._repos.get(name)
                default = defaults.get(name)
                row = by_name.get(name)
                if row is None:
                    data = _deepcopy_default(default)
                    updated_at = ''
                else:
                    try:
                        data = json.loads(row[1])
                    except Exception:
                        data = _deepcopy_default(default)
                    updated_at = str((row or ['', '', ''])[2] or '')
                if isinstance(repo, PostgresRepository):
                    repo._cache_store(data, updated_at)
                out[name] = _maybe_copy_cached(data, share_cached=share_cached)
            return out
        except Exception:
            for name in missing:
                repo = self._repos.get(name)
                if repo is None:
                    out[name] = _deepcopy_default(defaults.get(name))
                    continue
                out[name] = repo.load(defaults.get(name), share_cached=share_cached)
            return out

    def inventory(self, include_counts: bool = True) -> dict[str, dict[str, Any]]:
        info: dict[str, dict[str, Any]] = {}
        for name, repo in self._repos.items():
            exists = True
            path = getattr(repo, 'descriptor', lambda: getattr(repo, 'path', ''))()
            if isinstance(repo, JsonRepository):
                exists = os.path.exists(repo.path)
            count_val = 0
            count_estimated = False
            if include_counts:
                count_val = repo.count()
            else:
                # V119US2: no cargar payloads completos ni abrir 18 conexiones
                # solamente para mostrar estado de backend durante el arranque.
                if isinstance(repo, PostgresRepository):
                    with repo._lock:
                        if repo._cache_count is not None:
                            count_val = int(repo._cache_count)
                        else:
                            count_val = 0
                            count_estimated = True
                else:
                    try:
                        count_val = repo.count()
                    except Exception:
                        count_val = 0
            info[name] = {
                'mode': self.mode,
                'path': path,
                'exists': exists,
                'count': count_val,
                'count_estimated': count_estimated,
            }
        return info


def build_default_file_map() -> dict[str, str]:
    return {
        'clientes': getattr(cfg, 'ARCHIVO_CLIENTES', os.path.join(cfg.BASE_DIR, 'clientes.json')),
        'proveedores': getattr(cfg, 'ARCHIVO_PROVEEDORES', os.path.join(cfg.BASE_DIR, 'proveedores.json')),
        'facturas': getattr(cfg, 'ARCHIVO_FACTURAS', os.path.join(cfg.BASE_DIR, 'facturas.json')),
        'recibos': getattr(cfg, 'ARCHIVO_RECIBOS', os.path.join(cfg.BASE_DIR, 'recibos.json')),
        'remitos': getattr(cfg, 'ARCHIVO_REMITOS', os.path.join(cfg.BASE_DIR, 'remitos.json')),
        'ordenes_servicio': getattr(cfg, 'ARCHIVO_ORDENES_SERVICIO', os.path.join(cfg.BASE_DIR, 'ordenes_servicio.json')),
        'resumenes': getattr(cfg, 'ARCHIVO_RESUMENES', os.path.join(cfg.BASE_DIR, 'resumenes_cuenta.json')),
        'compras': getattr(cfg, 'ARCHIVO_COMPRAS', os.path.join(cfg.BASE_DIR, 'compras.json')),
        'caja': getattr(cfg, 'ARCHIVO_CAJA', os.path.join(cfg.BASE_DIR, 'caja.json')),
        'listas': getattr(cfg, 'ARCHIVO_LISTAS', os.path.join(cfg.BASE_DIR, 'listas_guardadas.json')),
        'productos': getattr(cfg, 'ARCHIVO_PRODUCTOS', os.path.join(cfg.BASE_DIR, 'productos.json')),
        'stock_movimientos': getattr(cfg, 'ARCHIVO_STOCK_MOVIMIENTOS', os.path.join(cfg.BASE_DIR, 'stock_movimientos.json')),
        'usuarios': getattr(cfg, 'ARCHIVO_USUARIOS', os.path.join(cfg.BASE_DIR, 'usuarios.json')),
        'roles': getattr(cfg, 'ARCHIVO_ROLES', os.path.join(cfg.BASE_DIR, 'roles.json')),
        'auditoria_usuarios': getattr(cfg, 'ARCHIVO_AUDITORIA_USUARIOS', os.path.join(cfg.BASE_DIR, 'auditoria_usuarios.json')),
        'seguridad_operativa': getattr(cfg, 'ARCHIVO_SEGURIDAD_OPERATIVA', os.path.join(cfg.BASE_DIR, 'seguridad_operativa.json')),
        'escalabilidad_operativa': getattr(cfg, 'ARCHIVO_ESCALABILIDAD_OPERATIVA', os.path.join(cfg.BASE_DIR, 'escalabilidad_operativa.json')),
        'archivos_generados': getattr(cfg, 'ARCHIVO_ARCHIVOS_GENERADOS', os.path.join(cfg.BASE_DIR, 'archivos_generados.json')),
        'sincronizacion_operativa': getattr(cfg, 'ARCHIVO_SINCRONIZACION_OPERATIVA', os.path.join(cfg.BASE_DIR, 'sincronizacion_operativa.json')),
    }
