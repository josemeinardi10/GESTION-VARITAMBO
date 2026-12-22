# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import uuid
import threading
import queue
from datetime import datetime
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import messagebox, ttk

from openpyxl import Workbook, load_workbook

from gv_core_config import BASE_DIR, ARCHIVO_AFIP_CFG, ARCHIVO_DB_CLIENTES, ARCHIVO_DB_PROVEEDORES, ARCHIVO_PROVEEDORES, CARPETA_DB_PROVEEDORES
from gv_core_utils import (
    CONDICIONES_IVA_FISCALES,
    cuit_formatear,
    cond_iva_normalizar,
    load_json,
    save_json,
    solo_digitos,
    validar_datos_fiscales_basicos,
    validar_datos_cliente_abm,
)

_ORIG_FAC_EMITIR = None


def _gen_internal_uid(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex}"


def _cli_key_for_record(record: dict | None, ensure: bool = False) -> str:
    rec = record if isinstance(record, dict) else {}
    key = solo_digitos(rec.get('cuit', ''))
    if key:
        return key
    uid = str(rec.get('_uid') or '').strip()
    if not uid and ensure and isinstance(rec, dict):
        uid = _gen_internal_uid('cli')
        rec['_uid'] = uid
    return uid


def _cli_find_by_key(self, key: str):
    key_txt = str(key or '').strip()
    if not key_txt:
        return None
    for row in list(getattr(self, 'clientes', []) or []):
        if _cli_key_for_record(row, ensure=False) == key_txt:
            return row
    return None


def _prov_key_for_record(record: dict | None, ensure: bool = False) -> str:
    rec = record if isinstance(record, dict) else {}
    key = solo_digitos(rec.get('cuit', ''))
    if key:
        return key
    uid = str(rec.get('_uid') or '').strip()
    if not uid and ensure and isinstance(rec, dict):
        uid = _gen_internal_uid('prov')
        rec['_uid'] = uid
    return uid


def _prov_find_by_key(self, key: str):
    key_txt = str(key or '').strip()
    if not key_txt:
        return None
    for row in list(getattr(self, 'proveedores', []) or []):
        if _prov_key_for_record(row, ensure=False) == key_txt:
            return row
    return None


def _fiscal_color_estado(texto: str) -> str:
    txt = str(texto or '').strip().lower()
    if txt.startswith('ok'):
        return '#1f7a1f'
    if 'válido' in txt and 'revisar' not in txt:
        return '#1f7a1f'
    if 'advert' in txt or 'conviene' in txt:
        return '#8a6d1d'
    return '#9b1c1c' if txt else '#555555'

def _xml_local_name(tag) -> str:
    txt = str(tag or '')
    return txt.rsplit('}', 1)[-1] if '}' in txt else txt


def _xml_find_first(elem, name: str):
    if elem is None:
        return None
    for child in elem.iter():
        if _xml_local_name(child.tag) == name:
            return child
    return None


def _xml_children(elem, name: str) -> list:
    if elem is None:
        return []
    return [child for child in list(elem) if _xml_local_name(child.tag) == name]


def _xml_text(elem, name: str, default: str = '') -> str:
    node = _xml_find_first(elem, name)
    if node is None or node.text is None:
        return default
    return str(node.text).strip()


def _afip_resolver_rutas_cfg(cfg: dict) -> dict:
    data = dict(cfg or {})
    cert_path = str(data.get('cert_path', '') or '').strip()
    key_path = str(data.get('key_path', '') or '').strip()
    base_dir = os.path.dirname(ARCHIVO_AFIP_CFG)
    app_dir = os.path.dirname(__file__)

    def _resolver(path_txt: str) -> str:
        path_txt = str(path_txt or '').strip()
        if not path_txt:
            return ''
        if os.path.isabs(path_txt):
            return path_txt
        p = os.path.join(base_dir, path_txt)
        if os.path.exists(p):
            return p
        p2 = os.path.join(app_dir, path_txt)
        if os.path.exists(p2):
            return p2
        return path_txt

    data['cert_path'] = _resolver(cert_path)
    data['key_path'] = _resolver(key_path)
    data['cuit_emisor'] = solo_digitos(str(data.get('cuit_emisor', '')))
    data['env'] = str(data.get('env', 'HOMOLOGACION') or 'HOMOLOGACION').strip().upper()
    return data


def _padron_status_set(var, lbl, texto: str, color: str = '#555555'):
    try:
        var.set(texto)
    except Exception:
        pass
    try:
        lbl.configure(fg=color)
    except Exception:
        pass


def _padron_info_resumida(data: dict) -> str:
    nombre = str(data.get('nombre', '') or '').strip()
    estado = str(data.get('estado_clave', '') or '').strip()
    cond = str(data.get('cond_iva_sugerida', '') or '').strip()
    partes = []
    if nombre:
        partes.append(nombre)
    if estado:
        partes.append(f'Estado: {estado}')
    if cond:
        partes.append(f'Condición sugerida: {cond}')
    return ' | '.join(partes) if partes else 'Consulta ARCA realizada.'

def _afip_cfg_padron(self) -> dict:
    try:
        cfg = self._afip_load_cfg() if hasattr(self, '_afip_load_cfg') else load_json(ARCHIVO_AFIP_CFG, {})
    except Exception:
        cfg = load_json(ARCHIVO_AFIP_CFG, {})
    return _afip_resolver_rutas_cfg(cfg)


def _padron_consulta_habilitada(cfg: dict | None) -> bool:
    data = dict(cfg or {})
    val = data.get('padron_enabled', False)
    if isinstance(val, str):
        return val.strip().lower() in ('1', 'true', 'si', 'sí', 'yes', 'on')
    return bool(val)


def _padron_texto_pausado() -> str:
    return (
        'La consulta online a ARCA quedó pausada temporalmente en esta versión. '
        'Podés seguir cargando clientes y proveedores manualmente. '
        'Para reactivarla más adelante, cambiá "padron_enabled" a true en afip_config.json.'
    )


def _padron_log_linea(texto: str) -> None:
    try:
        log_dir = os.path.join(BASE_DIR, 'LOGS', 'CRASH')
        os.makedirs(log_dir, exist_ok=True)
        with open(os.path.join(log_dir, 'clientes_arca_endpoint_v119ux2.txt'), 'a', encoding='utf-8', errors='ignore') as f:
            f.write(f"{datetime.now().isoformat(timespec='seconds')} | {texto}\n")
    except Exception:
        pass


def _padron_cfg_list(data: dict, *keys) -> list[str]:
    out = []
    for key in keys:
        val = (data or {}).get(key)
        if isinstance(val, str):
            vals = [x.strip() for x in val.replace(';', ',').split(',')]
        elif isinstance(val, (list, tuple)):
            vals = [str(x or '').strip() for x in val]
        else:
            vals = []
        for item in vals:
            if item and item not in out:
                out.append(item)
    return out


def _padron_url_candidates(cfg: dict, env: str) -> list[str]:
    data = dict(cfg or {})
    env = str(env or '').upper()
    candidates = []

    # Permite forzar manualmente una URL desde afip_config.json si ARCA vuelve a cambiar host.
    candidates.extend(_padron_cfg_list(data, 'padron_url', 'padron_urls'))
    if env == 'HOMOLOGACION':
        candidates.extend(_padron_cfg_list(data, 'padron_url_homologacion', 'padron_urls_homologacion'))
        # Fallbacks conocidos: primero AFIP clásico por compatibilidad de DNS, luego ARCA.
        candidates.extend([
            'https://awshomo.afip.gov.ar/sr-padron/webservices/personaServiceA5',
            'https://awshomo.arca.gov.ar/sr-padron/webservices/personaServiceA5',
        ])
    else:
        candidates.extend(_padron_cfg_list(data, 'padron_url_produccion', 'padron_urls_produccion'))
        candidates.extend([
            'https://aws.afip.gov.ar/sr-padron/webservices/personaServiceA5',
            'https://aws.arca.gov.ar/sr-padron/webservices/personaServiceA5',
        ])

    clean = []
    for url in candidates:
        u = str(url or '').strip()
        if not u:
            continue
        if u.endswith('?WSDL') or u.endswith('?wsdl'):
            u = u[:-5]
        u = u.rstrip('?')
        if u not in clean:
            clean.append(u)
    return clean


def _padron_error_usuario(exc: Exception | str) -> str:
    msg = str(exc or '').strip()
    low = msg.lower()
    if 'nameresolutionerror' in low or 'failed to resolve' in low or 'getaddrinfo failed' in low or 'no se pudo resolver' in low:
        return (
            'No se pudo resolver el servidor de ARCA/AFIP para consultar CUIT.\n\n'
            'El programa probó los endpoints configurados, pero Windows/DNS no pudo resolver el host. '
            'Revisá Internet, DNS, firewall/proxy, o configurá una URL alternativa en afip_config.json.\n\n'
            'El detalle técnico quedó guardado en LOGS/CRASH/clientes_arca_endpoint_v119ux2.txt.'
        )
    if '401' in low or '403' in low or 'no autorizado' in low or 'not authorized' in low:
        return (
            'ARCA/AFIP rechazó la consulta por autorización.\n\n'
            'Revisá que el certificado/computador fiscal tenga asociado el servicio '
            'ws_sr_constancia_inscripcion en Administrador de Relaciones.'
        )
    if 'timed out' in low or 'timeout' in low:
        return (
            'La consulta a ARCA/AFIP tardó demasiado y se canceló.\n\n'
            'Probá nuevamente. Si se repite, revisá conexión a Internet/firewall o el estado del servicio ARCA.'
        )
    if len(msg) > 420:
        return msg[:417] + '...\n\nDetalle completo en LOGS/CRASH/clientes_arca_endpoint_v119ux2.txt.'
    return msg


def _padron_soap_post_con_fallback(self, *, cfg: dict, env: str, action: str, envelope: str, req_file: str, resp_file: str) -> str:
    urls = _padron_url_candidates(cfg, env)
    if not urls:
        raise RuntimeError('No hay URL configurada para el servicio de padrón ARCA/AFIP.')
    last_exc = None
    intentos = []
    for idx, url in enumerate(urls, 1):
        try:
            _padron_log_linea(f'Intento padrón {idx}/{len(urls)} URL={url}')
            xml = self._afip_soap_post_requests(
                url=url,
                action=action,
                envelope=envelope,
                req_file=req_file,
                resp_file=resp_file,
            )
            _padron_log_linea(f'OK padrón URL={url}')
            return xml
        except Exception as exc:
            last_exc = exc
            detalle = repr(exc)
            intentos.append(f'{url} -> {detalle}')
            _padron_log_linea(f'ERROR padrón URL={url} | {detalle}')
            continue
    resumen = ' | '.join(intentos[-3:])
    raise RuntimeError(f'No se pudo consultar padrón ARCA/AFIP por ningún endpoint. Último error: {last_exc}. Intentos: {resumen}')


def _padron_estado_reposo(self, *, registro_cargado: bool = False) -> tuple[str, str]:
    cfg = _afip_cfg_padron(self)
    if not _padron_consulta_habilitada(cfg):
        return 'ARCA: consulta pausada temporalmente', '#8a6d1d'
    return ('ARCA: registro cargado' if registro_cargado else 'ARCA: sin consultar', '#555555')


def _padron_inferir_cond_iva(data: dict, actual: str = '') -> str:
    actual_norm = cond_iva_normalizar(actual)
    impuestos_mono = data.get('impuestos_monotributo') or []
    for imp in impuestos_mono:
        desc = str((imp or {}).get('descripcion', '') or '').upper()
        if 'MONOTRIBUTO' in desc:
            return 'Monotributo'
    impuestos_rg = data.get('impuestos_rg') or []
    for imp in impuestos_rg:
        desc = str((imp or {}).get('descripcion', '') or '').upper()
        estado = str((imp or {}).get('estado', '') or '').upper()
        if 'IVA' in desc and (not estado or estado == 'AC'):
            return 'Responsable Inscripto'
    return actual_norm if actual_norm in CONDICIONES_IVA_FISCALES else ''


def _afip_cfg_disponible_padron(self) -> dict:
    cfg = _afip_cfg_padron(self)
    if not _padron_consulta_habilitada(cfg):
        return {'ok': False, 'detalle': _padron_texto_pausado(), 'cfg': cfg, 'disabled': True}
    cuit_emisor = cfg.get('cuit_emisor', '')
    cert_path = cfg.get('cert_path', '')
    key_path = cfg.get('key_path', '')
    if not cuit_emisor:
        return {'ok': False, 'detalle': 'Falta configurar cuit_emisor en afip_config.json.', 'cfg': cfg}
    if not cert_path or not key_path:
        return {'ok': False, 'detalle': 'Faltan cert_path o key_path en afip_config.json.', 'cfg': cfg}
    if not os.path.exists(cert_path) or not os.path.exists(key_path):
        return {'ok': False, 'detalle': 'No existe cert_path o key_path configurado en afip_config.json.', 'cfg': cfg}
    if not hasattr(self, '_afip_wsaa_get_token_sign') or not hasattr(self, '_afip_soap_post_requests'):
        return {'ok': False, 'detalle': 'Esta versión no tiene cargado el soporte WSAA/ARCA.', 'cfg': cfg}
    return {'ok': True, 'detalle': '', 'cfg': cfg}


def _padron_parse_persona_xml(xml: str) -> dict:
    root = ET.fromstring(xml)
    fault = _xml_find_first(root, 'faultstring')
    if fault is not None and str(fault.text or '').strip():
        raise RuntimeError(str(fault.text or '').strip())

    persona = _xml_find_first(root, 'personaReturn')
    if persona is None:
        ret = _xml_find_first(root, 'return')
        if ret is not None and _xml_find_first(ret, 'appserver') is not None:
            app = _xml_text(ret, 'appserver')
            auth = _xml_text(ret, 'authserver')
            db = _xml_text(ret, 'dbserver')
            raise RuntimeError(f'Servicio sin datos. appserver={app} authserver={auth} dbserver={db}')
        raise RuntimeError('ARCA no devolvió datos del padrón.')

    datos_generales = _xml_find_first(persona, 'datosGenerales')
    domicilio = _xml_find_first(datos_generales, 'domicilioFiscal')
    nombre = ' '.join(x for x in [_xml_text(datos_generales, 'apellido'), _xml_text(datos_generales, 'nombre')] if x).strip()
    razon_social = _xml_text(datos_generales, 'razonSocial')
    nombre_final = razon_social or nombre

    errores = []
    for tag in ('errorConstancia', 'errorRegimenGeneral', 'errorMonotributo'):
        node = _xml_find_first(persona, tag)
        if node is None:
            continue
        hijos = _xml_children(node, 'error')
        if hijos:
            for child in hijos:
                txt = str(child.text or '').strip()
                if txt:
                    errores.append(txt)
        else:
            txt = str(node.text or '').strip()
            if txt:
                errores.append(txt)

    datos_rg = _xml_find_first(persona, 'datosRegimenGeneral')
    datos_mono = _xml_find_first(persona, 'datosMonotributo')
    impuestos_rg = []
    for imp in _xml_children(datos_rg, 'impuesto'):
        impuestos_rg.append({
            'descripcion': _xml_text(imp, 'descripcionImpuesto'),
            'estado': _xml_text(imp, 'estadoImpuesto'),
            'id': _xml_text(imp, 'idImpuesto'),
            'motivo': _xml_text(imp, 'motivo'),
            'periodo': _xml_text(imp, 'periodo'),
        })
    impuestos_mono = []
    for imp in _xml_children(datos_mono, 'impuesto'):
        impuestos_mono.append({
            'descripcion': _xml_text(imp, 'descripcionImpuesto'),
            'estado': _xml_text(imp, 'estadoImpuesto'),
            'id': _xml_text(imp, 'idImpuesto'),
            'motivo': _xml_text(imp, 'motivo'),
            'periodo': _xml_text(imp, 'periodo'),
        })

    categoria_mono = _xml_find_first(datos_mono, 'categoriaMonotributo')

    data = {
        'cuit': _xml_text(datos_generales, 'idPersona'),
        'nombre': nombre_final,
        'nombre_persona': _xml_text(datos_generales, 'nombre'),
        'apellido': _xml_text(datos_generales, 'apellido'),
        'razon_social': razon_social,
        'estado_clave': _xml_text(datos_generales, 'estadoClave'),
        'tipo_persona': _xml_text(datos_generales, 'tipoPersona'),
        'direccion': _xml_text(domicilio, 'direccion'),
        'localidad': _xml_text(domicilio, 'localidad'),
        'provincia': _xml_text(domicilio, 'descripcionProvincia'),
        'cod_postal': _xml_text(domicilio, 'codPostal'),
        'categoria_monotributo': _xml_text(categoria_mono, 'descripcionCategoria'),
        'impuestos_rg': impuestos_rg,
        'impuestos_monotributo': impuestos_mono,
        'errores': errores,
    }
    data['cond_iva_sugerida'] = _padron_inferir_cond_iva(data)
    return data


def _padron_consultar_arca(self, cuit: str) -> dict:
    status = _afip_cfg_disponible_padron(self)
    if not status['ok']:
        raise RuntimeError(status['detalle'])
    cfg = status['cfg']
    env = str(cfg.get('env', 'HOMOLOGACION') or 'HOMOLOGACION').upper()
    cuit_emisor = solo_digitos(str(cfg.get('cuit_emisor', '')))
    cert_path = str(cfg.get('cert_path', '') or '').strip()
    key_path = str(cfg.get('key_path', '') or '').strip()
    cuit_consulta = solo_digitos(cuit)
    if len(cuit_consulta) != 11:
        raise RuntimeError('El CUIT consultado debe tener 11 dígitos.')

    try:
        token, sign = self._afip_wsaa_get_token_sign(
            env=env,
            cert_path=cert_path,
            key_path=key_path,
            service='ws_sr_constancia_inscripcion',
        )
    except Exception as exc:
        msg = str(exc or '').strip()
        if 'logincms' in msg.lower() or 'wsaa' in msg.lower():
            raise RuntimeError(
                'No se pudo autenticar en ARCA/WSAA para consultar padrón. '
                'Revisá ambiente (HOMOLOGACION/PRODUCCION), certificado, clave privada '
                'y la autorización del servicio ws_sr_constancia_inscripcion. '
                f'Detalle técnico: {msg}'
            ) from exc
        raise

    ns = 'http://a5.soap.ws.server.puc.sr/'
    soap_ns = 'http://schemas.xmlsoap.org/soap/envelope/'
    envelope = f'''<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope xmlns:soapenv="{soap_ns}" xmlns:a5="{ns}">
  <soapenv:Header/>
  <soapenv:Body>
    <a5:getPersona_v2>
      <token>{token}</token>
      <sign>{sign}</sign>
      <cuitRepresentada>{cuit_emisor}</cuitRepresentada>
      <idPersona>{cuit_consulta}</idPersona>
    </a5:getPersona_v2>
  </soapenv:Body>
</soapenv:Envelope>'''

    xml = _padron_soap_post_con_fallback(
        self,
        cfg=cfg,
        env=env,
        action='getPersona_v2',
        envelope=envelope,
        req_file='ARCA_PADRON_LAST_REQUEST.xml',
        resp_file='ARCA_PADRON_LAST_RESPONSE.xml',
    )
    data = _padron_parse_persona_xml(xml)
    if not data.get('cuit'):
        data['cuit'] = cuit_consulta
    return data


def _cli_aplicar_datos_arca(self, data: dict, *, solo_vacios: bool = False):
    nombre = str(data.get('nombre', '') or '').strip()
    direccion = str(data.get('direccion', '') or '').strip()
    localidad = str(data.get('localidad', '') or '').strip()
    provincia = str(data.get('provincia', '') or '').strip()
    cuit = cuit_formatear(data.get('cuit') or self.cli_cuit.get())
    cond = cond_iva_normalizar(data.get('cond_iva_sugerida', '') or self.cli_cond_iva.get())

    if cuit:
        self.cli_cuit.set(cuit)
    if nombre and ((not solo_vacios) or not self.cli_nombre.get().strip()):
        self.cli_nombre.set(nombre)
    if direccion and ((not solo_vacios) or not self.cli_dir.get().strip()):
        self.cli_dir.set(direccion)
    if localidad and ((not solo_vacios) or not self.cli_localidad.get().strip()):
        self.cli_localidad.set(localidad)
    if provincia and ((not solo_vacios) or not self.cli_provincia.get().strip()):
        self.cli_provincia.set(provincia)
    if cond in CONDICIONES_IVA_FISCALES and ((not solo_vacios) or not self.cli_cond_iva.get().strip() or self.cli_cond_iva.get().strip() == 'Consumidor Final'):
        self.cli_cond_iva.set(cond)
    self._cli_actualizar_estado_fiscal()


def _cli_actualizar_estado_padron(self, texto: str, color: str = '#555555'):
    if hasattr(self, 'cli_padron_estado_var') and hasattr(self, 'cli_padron_estado_lbl'):
        _padron_status_set(self.cli_padron_estado_var, self.cli_padron_estado_lbl, texto, color)


def _cli_consultar_arca_click(self, *, silencioso: bool = False):
    cuit = solo_digitos(self.cli_cuit.get())
    if len(cuit) != 11:
        if not silencioso:
            messagebox.showwarning('ARCA', 'Primero cargá un CUIT válido de 11 dígitos.')
        self._cli_actualizar_estado_padron('ARCA: CUIT incompleto', '#8a6d1d')
        return None
    status = _afip_cfg_disponible_padron(self)
    if not status['ok']:
        if not silencioso:
            messagebox.showinfo('ARCA', status['detalle'])
        self._cli_actualizar_estado_padron('ARCA: consulta pausada temporalmente' if status.get('disabled') else 'ARCA: sin configurar', '#8a6d1d')
        return None
    env_txt = str(status.get('cfg', {}).get('env', 'HOMOLOGACION') or 'HOMOLOGACION').upper()
    self._cli_actualizar_estado_padron(f'ARCA: consultando en {env_txt}...', '#1f4e79')
    try:
        data = _padron_consultar_arca(self, cuit)
        self._cli_aplicar_datos_arca(data)
        self._cli_last_arca_cuit = cuit
        self._cli_actualizar_estado_padron('ARCA: ' + _padron_info_resumida(data), '#1f7a1f')
        if not silencioso:
            detalle = _padron_info_resumida(data)
            if data.get('errores'):
                detalle += '\n\nAvisos del padrón:\n' + '\n'.join(data['errores'])
            messagebox.showinfo('ARCA', detalle)
        return data
    except Exception as exc:
        _padron_log_linea('ERROR consulta cliente: ' + repr(exc))
        msg_usuario = _padron_error_usuario(exc)
        self._cli_actualizar_estado_padron('ARCA: no se pudo consultar. Ver detalle en log.', '#8a6d1d')
        if not silencioso:
            messagebox.showwarning('ARCA/AFIP', msg_usuario)
        return None


def _cli_cuit_focus_out(self):
    self.cli_cuit.set(cuit_formatear(self.cli_cuit.get()))
    self._cli_actualizar_estado_fiscal()
    cuit = solo_digitos(self.cli_cuit.get())
    if not _padron_consulta_habilitada(_afip_cfg_padron(self)):
        self._cli_actualizar_estado_padron('ARCA: consulta pausada temporalmente', '#8a6d1d')
        return
    if len(cuit) != 11:
        self._cli_actualizar_estado_padron('ARCA: sin consultar', '#555555')
        return
    if getattr(self, '_cli_last_arca_cuit', '') == cuit:
        self._cli_actualizar_estado_padron('ARCA: datos ya consultados para este CUIT', '#555555')
        return
    self._cli_actualizar_estado_padron('ARCA: listo para consultar', '#555555')


def _prov_aplicar_datos_arca(self, data: dict, *, solo_vacios: bool = False):
    nombre = str(data.get('nombre', '') or '').strip()
    direccion = str(data.get('direccion', '') or '').strip()
    localidad = str(data.get('localidad', '') or '').strip()
    provincia = str(data.get('provincia', '') or '').strip()
    cuit = cuit_formatear(data.get('cuit') or self.prov_cuit.get())
    cond = cond_iva_normalizar(data.get('cond_iva_sugerida', '') or self.prov_cond_iva.get())

    if cuit:
        self.prov_cuit.set(cuit)
    if nombre and ((not solo_vacios) or not self.prov_nombre.get().strip()):
        self.prov_nombre.set(nombre)
    if direccion and ((not solo_vacios) or not self.prov_dir.get().strip()):
        self.prov_dir.set(direccion)
    if localidad and ((not solo_vacios) or not self.prov_loc.get().strip()):
        self.prov_loc.set(localidad)
    if provincia and ((not solo_vacios) or not self.prov_prov.get().strip()):
        self.prov_prov.set(provincia)
    if cond in CONDICIONES_IVA_FISCALES and ((not solo_vacios) or not self.prov_cond_iva.get().strip() or self.prov_cond_iva.get().strip() == 'Consumidor Final'):
        self.prov_cond_iva.set(cond)
    self._prov_actualizar_estado_fiscal()


def _prov_actualizar_estado_padron(self, texto: str, color: str = '#555555'):
    if hasattr(self, 'prov_padron_estado_var') and hasattr(self, 'prov_padron_estado_lbl'):
        _padron_status_set(self.prov_padron_estado_var, self.prov_padron_estado_lbl, texto, color)


def _prov_consultar_arca_click(self, *, silencioso: bool = False):
    cuit = solo_digitos(self.prov_cuit.get())
    if len(cuit) != 11:
        if not silencioso:
            messagebox.showwarning('ARCA', 'Primero cargá un CUIT válido de 11 dígitos.')
        self._prov_actualizar_estado_padron('ARCA: CUIT incompleto', '#8a6d1d')
        return None
    status = _afip_cfg_disponible_padron(self)
    if not status['ok']:
        if not silencioso:
            messagebox.showinfo('ARCA', status['detalle'])
        self._prov_actualizar_estado_padron('ARCA: consulta pausada temporalmente' if status.get('disabled') else 'ARCA: sin configurar', '#8a6d1d')
        return None
    env_txt = str(status.get('cfg', {}).get('env', 'HOMOLOGACION') or 'HOMOLOGACION').upper()
    self._prov_actualizar_estado_padron(f'ARCA: consultando en {env_txt}...', '#1f4e79')
    try:
        data = _padron_consultar_arca(self, cuit)
        self._prov_aplicar_datos_arca(data)
        self._prov_last_arca_cuit = cuit
        self._prov_actualizar_estado_padron('ARCA: ' + _padron_info_resumida(data), '#1f7a1f')
        if not silencioso:
            detalle = _padron_info_resumida(data)
            if data.get('errores'):
                detalle += '\n\nAvisos del padrón:\n' + '\n'.join(data['errores'])
            messagebox.showinfo('ARCA', detalle)
        return data
    except Exception as exc:
        _padron_log_linea('ERROR consulta proveedor: ' + repr(exc))
        msg_usuario = _padron_error_usuario(exc)
        self._prov_actualizar_estado_padron('ARCA: no se pudo consultar. Ver detalle en log.', '#8a6d1d')
        if not silencioso:
            messagebox.showwarning('ARCA/AFIP', msg_usuario)
        return None


def _prov_cuit_focus_out(self):
    self.prov_cuit.set(cuit_formatear(self.prov_cuit.get()))
    self._prov_actualizar_estado_fiscal()
    cuit = solo_digitos(self.prov_cuit.get())
    if not _padron_consulta_habilitada(_afip_cfg_padron(self)):
        self._prov_actualizar_estado_padron('ARCA: consulta pausada temporalmente', '#8a6d1d')
        return
    if len(cuit) != 11:
        self._prov_actualizar_estado_padron('ARCA: sin consultar', '#555555')
        return
    if getattr(self, '_prov_last_arca_cuit', '') == cuit:
        self._prov_actualizar_estado_padron('ARCA: datos ya consultados para este CUIT', '#555555')
        return
    self._prov_actualizar_estado_padron('ARCA: listo para consultar', '#555555')



def _cli_estado_fiscal(self) -> dict:
    return validar_datos_cliente_abm(
        nombre=self.cli_nombre.get(),
        cuit=self.cli_cuit.get(),
        cond_iva=self.cli_cond_iva.get(),
        email=self.cli_email.get(),
    )


def _cli_actualizar_estado_fiscal(self, *_args):
    if not hasattr(self, 'cli_fiscal_estado_var'):
        return
    info = self._cli_estado_fiscal()
    self.cli_fiscal_estado_var.set(f"Estado fiscal: {info['texto']}")
    try:
        self.cli_fiscal_estado_lbl.configure(fg=_fiscal_color_estado(info['texto']))
    except Exception:
        pass


def _cli_validar_click(self):
    info = self._cli_estado_fiscal()
    self._cli_actualizar_estado_fiscal()
    titulo = 'Validación fiscal'
    if info['ok']:
        detalle = f"CUIT / DNI / identificador: {info['cuit']}\nCondición fiscal: {info['cond_iva']}"
        if info['advertencias']:
            detalle += '\n\n' + '\n'.join(info['advertencias'])
        messagebox.showinfo(titulo, detalle)
    else:
        messagebox.showwarning(titulo, '\n'.join(info['errores']))


def _crear_tab_clientes(self):
    frame = tk.Frame(self.notebook)
    self.notebook.add(frame, text='Clientes')

    top = tk.Frame(frame)
    top.pack(fill='x', padx=10, pady=6)

    tk.Label(top, text='Buscar por').pack(side='left')
    cb = ttk.Combobox(top, textvariable=self.cli_buscar_por,
                      values=['Todos', 'Nombre', 'CUIT', 'Teléfono', 'Dirección', 'Localidad', 'Provincia', 'Cond. IVA'],
                      width=12, state='readonly')
    cb.pack(side='left', padx=6)
    cb.bind('<<ComboboxSelected>>', lambda e: self._cli_filtrar())

    tk.Label(top, text='Texto').pack(side='left')
    try:
        self.cli_buscar_var.trace_add('write', lambda *_: self._cli_filtrar())
    except Exception:
        pass
    tk.Entry(top, textvariable=self.cli_buscar_var, width=35).pack(side='left', padx=6)

    tk.Button(top, text='Mostrar todos', command=self._cli_mostrar_todos).pack(side='left', padx=2)
    tk.Button(top, text='Limpiar', command=self._cli_limpiar_busqueda).pack(side='left', padx=2)

    form = tk.Frame(frame)
    form.pack(fill='x', padx=10, pady=6)

    campos_cli = [
        ('Nombre', self.cli_nombre, 30),
        ('CUIT', self.cli_cuit, 18),
        ('Teléfono', self.cli_tel, 18),
        ('Dirección', self.cli_dir, 32),
        ('Localidad', self.cli_localidad, 18),
        ('Provincia', self.cli_provincia, 18),
    ]
    for idx, (lbl, var, ancho) in enumerate(campos_cli):
        tk.Label(form, text=lbl).grid(row=0, column=idx, sticky='w')
        ent = tk.Entry(form, textvariable=var, width=ancho)
        ent.grid(row=1, column=idx, padx=4, sticky='w')
        if lbl == 'CUIT':
            ent.bind('<FocusOut>', lambda _e: self._cli_cuit_focus_out())

    tk.Label(form, text='Cond. fiscal').grid(row=2, column=0, sticky='w', pady=(6, 0))
    ttk.Combobox(
        form,
        textvariable=self.cli_cond_iva,
        values=CONDICIONES_IVA_FISCALES,
        width=22,
        state='readonly',
    ).grid(row=3, column=0, padx=4, sticky='w')

    tk.Label(form, text='Email').grid(row=2, column=1, sticky='w', pady=(6, 0))
    tk.Entry(form, textvariable=self.cli_email, width=30).grid(row=3, column=1, columnspan=2, padx=4, sticky='we')

    if not hasattr(self, 'cli_fiscal_estado_var'):
        self.cli_fiscal_estado_var = tk.StringVar(value='Estado fiscal: -')
    self.cli_fiscal_estado_lbl = tk.Label(form, textvariable=self.cli_fiscal_estado_var, anchor='w')
    self.cli_fiscal_estado_lbl.grid(row=3, column=3, columnspan=2, sticky='w', padx=(10, 4))
    tk.Button(form, text='Validar datos fiscales', command=self._cli_validar_click).grid(row=3, column=5, sticky='w', padx=4)

    if not hasattr(self, 'cli_padron_estado_var'):
        self.cli_padron_estado_var = tk.StringVar(value='ARCA: sin consultar')
    self.cli_padron_estado_lbl = tk.Label(form, textvariable=self.cli_padron_estado_var, anchor='w')
    self.cli_padron_estado_lbl.grid(row=4, column=0, columnspan=5, sticky='w', padx=4, pady=(6, 0))
    self.cli_padron_btn = tk.Button(form, text='Consultar ARCA', command=self._cli_consultar_arca_click)
    self.cli_padron_btn.grid(row=4, column=5, sticky='w', padx=4, pady=(6, 0))

    try:
        if not _padron_consulta_habilitada(_afip_cfg_padron(self)):
            self.cli_padron_btn.configure(text='ARCA pausada')
    except Exception:
        pass

    for var in (self.cli_nombre, self.cli_cuit, self.cli_email, self.cli_cond_iva):
        try:
            var.trace_add('write', self._cli_actualizar_estado_fiscal)
        except Exception:
            pass

    acciones = tk.Frame(frame)
    acciones.pack(fill='x', padx=10, pady=4)
    tk.Button(acciones, text='Agregar', command=self._cli_agregar).pack(side='left', padx=2)
    tk.Button(acciones, text='Guardar cambios', command=self._cli_guardar).pack(side='left', padx=2)
    tk.Button(acciones, text='Eliminar', command=self._cli_eliminar).pack(side='left', padx=2)
    tk.Button(acciones, text='Limpiar form', command=self._cli_limpiar_form).pack(side='left', padx=10)

    cont = tk.Frame(frame)
    cont.pack(fill='both', expand=True, padx=10, pady=10)

    self.cli_tree = ttk.Treeview(cont, columns=('nombre', 'cuit', 'cond_iva', 'tel', 'dir', 'loc', 'prov'), show='headings')
    for col, txt, w in [
        ('nombre', 'Nombre', 220), ('cuit', 'CUIT', 150), ('cond_iva', 'Cond. fiscal', 170), ('tel', 'Teléfono', 130),
        ('dir', 'Dirección', 320), ('loc', 'Localidad', 150), ('prov', 'Provincia', 140)
    ]:
        self.cli_tree.heading(col, text=txt)
        self.cli_tree.column(col, width=w)

    vsb = ttk.Scrollbar(cont, orient='vertical', command=self.cli_tree.yview)
    self.cli_tree.configure(yscrollcommand=vsb.set)
    self.cli_tree.pack(side='left', fill='both', expand=True)
    vsb.pack(side='right', fill='y')

    self.cli_tree.bind('<<TreeviewSelect>>', self._cli_on_select)
    self._cli_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._cli_actualizar_estado_padron(_txt, _col)


def _cli_refrescar_tabla(self):
    self.cli_tree.delete(*self.cli_tree.get_children())
    fuente = self._clientes_filtrados if self._clientes_filtrados is not None else self.clientes
    selected_key = str(getattr(self, 'cli_sel_norm', '') or '').strip()
    selected_iid = None
    for c in self._ordenar_registros_por_nombre(fuente):
        iid = _cli_key_for_record(c, ensure=True) or ''
        try:
            self.cli_tree.insert('', 'end', iid=iid, values=(
                c.get('nombre', ''), c.get('cuit', ''), c.get('cond_iva', ''), c.get('telefono', ''),
                c.get('direccion', ''), c.get('localidad', ''), c.get('provincia', ''),
            ))
        except Exception:
            self.cli_tree.insert('', 'end', values=(
                c.get('nombre', ''), c.get('cuit', ''), c.get('cond_iva', ''), c.get('telefono', ''),
                c.get('direccion', ''), c.get('localidad', ''), c.get('provincia', ''),
            ))
        if selected_key and iid == selected_key:
            selected_iid = iid
    try:
        if selected_iid:
            self.cli_tree.selection_set(selected_iid)
            self.cli_tree.focus(selected_iid)
            self.cli_tree.see(selected_iid)
    except Exception:
        pass


def _cli_limpiar_form(self):
    self.cli_nombre.set('')
    self.cli_cuit.set('')
    self.cli_tel.set('')
    self.cli_dir.set('')
    self.cli_localidad.set('')
    self.cli_provincia.set('')
    self.cli_cond_iva.set('Consumidor Final')
    self.cli_email.set('')
    self.cli_sel_norm = None
    self._cli_last_arca_cuit = ''
    try:
        self.cli_tree.selection_remove(self.cli_tree.selection())
    except Exception:
        pass
    self._cli_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._cli_actualizar_estado_padron(_txt, _col)


def _cli_on_select(self, _=None):
    sel = self.cli_tree.selection()
    if not sel:
        return
    key = str(sel[0] or '').strip()
    vals = self.cli_tree.item(sel[0], 'values')
    cuit = vals[1] if len(vals) > 1 else ''
    obj = _cli_find_by_key(self, key or solo_digitos(cuit))
    if not obj:
        return
    self.cli_nombre.set(obj.get('nombre', ''))
    self.cli_cuit.set(obj.get('cuit', ''))
    self.cli_tel.set(obj.get('telefono', ''))
    self.cli_dir.set(obj.get('direccion', ''))
    self.cli_localidad.set(obj.get('localidad', ''))
    self.cli_provincia.set(obj.get('provincia', ''))
    self.cli_cond_iva.set(cond_iva_normalizar(obj.get('cond_iva', 'Consumidor Final')) or 'Consumidor Final')
    self.cli_email.set(obj.get('email', ''))
    self.cli_sel_norm = key or _cli_key_for_record(obj, ensure=True)
    self._cli_last_arca_cuit = solo_digitos(cuit)
    self._cli_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self, registro_cargado=True)
    self._cli_actualizar_estado_padron(_txt, _col)


def _cli_agregar(self):
    info = self._cli_estado_fiscal()
    if not info['ok']:
        messagebox.showwarning('Clientes', '\n'.join(info['errores']))
        return
    cuit_norm = info.get('cuit_norm') or ''
    if cuit_norm and any(solo_digitos(c.get('cuit', '')) == cuit_norm for c in self.clientes):
        messagebox.showwarning('Clientes', 'Ese CUIT / identificador ya existe.')
        return
    nuevo = {
        'nombre': info['nombre'],
        'cuit': info['cuit'],
        'telefono': self.cli_tel.get().strip(),
        'direccion': self.cli_dir.get().strip(),
        'localidad': self.cli_localidad.get().strip(),
        'provincia': self.cli_provincia.get().strip(),
        'cond_iva': info['cond_iva'] or 'Consumidor Final',
        'email': info['email'],
    }
    _cli_key_for_record(nuevo, ensure=True)
    self.clientes.append(nuevo)
    self._save_clientes()
    self._cli_mostrar_todos()
    self._cli_limpiar_form()
    self._refresh_client_combos()


def _migrar_clave_dict_por_cuit(dic: dict, anterior: str, nuevo: str):
    if not isinstance(dic, dict):
        return
    if anterior == nuevo or not anterior or not nuevo:
        return
    viejo = dic.pop(anterior, None)
    if viejo is None:
        return
    if nuevo not in dic:
        dic[nuevo] = viejo
        return
    actual = dic[nuevo]
    if isinstance(actual, list) and isinstance(viejo, list):
        actual.extend(viejo)
    elif isinstance(actual, dict) and isinstance(viejo, dict):
        for k, v in viejo.items():
            actual.setdefault(k, v)


def _cli_guardar(self):
    if not self.cli_sel_norm:
        messagebox.showinfo('Clientes', 'Seleccioná un cliente.')
        return
    info = self._cli_estado_fiscal()
    if not info['ok']:
        messagebox.showwarning('Clientes', '\n'.join(info['errores']))
        return
    obj = _cli_find_by_key(self, self.cli_sel_norm)
    if not obj:
        return
    nuevo_norm = info.get('cuit_norm') or _cli_key_for_record(obj, ensure=True)
    if info.get('cuit_norm') and nuevo_norm != self.cli_sel_norm and any(_cli_key_for_record(c, ensure=False) == nuevo_norm for c in self.clientes if c is not obj):
        messagebox.showwarning('Clientes', 'Ese CUIT / identificador ya existe.')
        return
    obj.update({
        'nombre': info['nombre'],
        'cuit': info['cuit'],
        'telefono': self.cli_tel.get().strip(),
        'direccion': self.cli_dir.get().strip(),
        'localidad': self.cli_localidad.get().strip(),
        'provincia': self.cli_provincia.get().strip(),
        'cond_iva': info['cond_iva'] or 'Consumidor Final',
        'email': info['email'],
    })
    if nuevo_norm != self.cli_sel_norm:
        try:
            _migrar_clave_dict_por_cuit(self.resumenes.setdefault('clientes', {}), self.cli_sel_norm, nuevo_norm)
        except Exception:
            pass
        try:
            _migrar_clave_dict_por_cuit(self.recibos.setdefault('clientes', {}), self.cli_sel_norm, nuevo_norm)
        except Exception:
            pass
        try:
            _migrar_clave_dict_por_cuit(self.facturas.setdefault('clientes', {}), self.cli_sel_norm, nuevo_norm)
        except Exception:
            pass
    if not info.get('cuit_norm'):
        _cli_key_for_record(obj, ensure=True)
    self.cli_sel_norm = nuevo_norm
    self._save_clientes()
    try:
        self._save_resumenes()
    except Exception:
        pass
    try:
        self._save_recibos()
    except Exception:
        pass
    try:
        self._save_facturas()
    except Exception:
        pass
    self._cli_mostrar_todos()
    self._cli_limpiar_form()
    self._refresh_client_combos()


def _cli_eliminar(self):
    if not self.cli_sel_norm:
        messagebox.showinfo('Clientes', 'Seleccioná un cliente.')
        return
    obj = _cli_find_by_key(self, self.cli_sel_norm)
    if not obj:
        messagebox.showinfo('Clientes', 'Seleccioná un cliente.')
        return
    if not messagebox.askyesno(
        'Eliminar cliente',
        '¿Eliminar definitivamente este cliente?\n\n(Se borrarán también sus Resúmenes y Recibos guardados en el programa)'
    ):
        return
    key = self.cli_sel_norm
    self.clientes = [c for c in self.clientes if _cli_key_for_record(c, ensure=False) != key]
    try:
        if isinstance(self.resumenes, dict):
            self.resumenes.setdefault('clientes', {})
            self.resumenes['clientes'].pop(key, None)
            self._save_resumenes()
    except Exception:
        pass
    try:
        if isinstance(self.recibos, dict):
            self.recibos.setdefault('clientes', {})
            self.recibos['clientes'].pop(key, None)
            self._save_recibos()
    except Exception:
        pass
    try:
        if isinstance(self.facturas, dict):
            self.facturas.setdefault('clientes', {})
            self.facturas['clientes'].pop(key, None)
            self._save_facturas()
    except Exception:
        pass
    self._save_clientes()
    self._cli_mostrar_todos()
    self._cli_limpiar_form()
    self._refresh_client_combos()


def _save_proveedores(self):
    self.proveedores = self._proveedores_ordenados()
    self.provdb['proveedores'] = self.proveedores
    if hasattr(self, '_repo_save_proveedores'):
        self._repo_save_proveedores(self.provdb)
    else:
        save_json(ARCHIVO_PROVEEDORES, self.provdb)
    try:
        self._sync_proveedores_excel()
    except Exception as e:
        messagebox.showwarning('PROVEEDORES.xlsx', f'No se pudo actualizar PROVEEDORES.xlsx\n{e}')


def _sync_proveedores_excel(self):
    os.makedirs(CARPETA_DB_PROVEEDORES, exist_ok=True)
    if not os.path.exists(ARCHIVO_DB_PROVEEDORES):
        wb = Workbook()
        ws = wb.active
        ws.title = 'PROVEEDORES'
        ws.append(['NOMBRE', 'CUIT', 'CONDICION IVA', 'TELEFONO', 'DIRECCION', 'LOCALIDAD', 'PROVINCIA', 'EMAIL', 'ESTADO', 'UID_INTERNO'])
        wb.save(ARCHIVO_DB_PROVEEDORES)

    wb = load_workbook(ARCHIVO_DB_PROVEEDORES)
    ws = wb.active
    headers = [str(c.value).strip().upper() if c.value is not None else '' for c in ws[1]]
    required = ['NOMBRE', 'CUIT', 'CONDICION IVA', 'TELEFONO', 'DIRECCION', 'LOCALIDAD', 'PROVINCIA', 'EMAIL', 'ESTADO', 'UID_INTERNO']
    for col in required:
        if col not in headers:
            headers.append(col)
            ws.cell(row=1, column=len(headers)).value = col
    col_idx = {h: i + 1 for i, h in enumerate(headers) if h}

    def _key_for_excel(row: dict | None) -> str:
        rec = row if isinstance(row, dict) else {}
        cuit_norm = solo_digitos(rec.get('cuit', ''))
        if cuit_norm:
            return f'cuit:{cuit_norm}'
        uid = str(rec.get('_uid') or '').strip()
        if uid:
            return f'uid:{uid}'
        return ''

    row_by_key = {}
    for r in range(2, ws.max_row + 1):
        cuit_val = ws.cell(row=r, column=col_idx['CUIT']).value
        uid_val = ws.cell(row=r, column=col_idx['UID_INTERNO']).value
        cuit_norm = solo_digitos(str(cuit_val or ''))
        uid_txt = str(uid_val or '').strip()
        key = f'cuit:{cuit_norm}' if cuit_norm else (f'uid:{uid_txt}' if uid_txt else '')
        if key:
            row_by_key[key] = r

    current = set()
    for prov in list(getattr(self, 'proveedores', []) or []):
        key = _key_for_excel(prov)
        if not key:
            continue
        current.add(key)
        r = row_by_key.get(key)
        if r is None:
            r = ws.max_row + 1
            row_by_key[key] = r
        ws.cell(row=r, column=col_idx['NOMBRE']).value = prov.get('nombre', '')
        ws.cell(row=r, column=col_idx['CUIT']).value = prov.get('cuit', '')
        ws.cell(row=r, column=col_idx['CONDICION IVA']).value = prov.get('cond_iva', '')
        ws.cell(row=r, column=col_idx['TELEFONO']).value = prov.get('telefono', '')
        ws.cell(row=r, column=col_idx['DIRECCION']).value = prov.get('direccion', '')
        ws.cell(row=r, column=col_idx['LOCALIDAD']).value = prov.get('localidad', '')
        ws.cell(row=r, column=col_idx['PROVINCIA']).value = prov.get('provincia', '')
        ws.cell(row=r, column=col_idx['EMAIL']).value = prov.get('email', '')
        ws.cell(row=r, column=col_idx['ESTADO']).value = 'ACTIVO'
        ws.cell(row=r, column=col_idx['UID_INTERNO']).value = str(prov.get('_uid', '') or '')

    for key, r in row_by_key.items():
        if key not in current and str(ws.cell(row=r, column=col_idx['ESTADO']).value or '').strip().upper() == 'ACTIVO':
            ws.cell(row=r, column=col_idx['ESTADO']).value = 'ELIMINADO'

    wb.save(ARCHIVO_DB_PROVEEDORES)


def _prov_estado_fiscal(self) -> dict:
    return validar_datos_fiscales_basicos(
        nombre=self.prov_nombre.get(),
        cuit=self.prov_cuit.get(),
        cond_iva=self.prov_cond_iva.get(),
        email=self.prov_email.get(),
        require_cuit=False,
    )


def _prov_actualizar_estado_fiscal(self, *_args):
    if not hasattr(self, 'prov_fiscal_estado_var'):
        return
    info = self._prov_estado_fiscal()
    self.prov_fiscal_estado_var.set(f"Estado fiscal: {info['texto']}")
    try:
        self.prov_fiscal_estado_lbl.configure(fg=_fiscal_color_estado(info['texto']))
    except Exception:
        pass


def _prov_validar_click(self):
    info = self._prov_estado_fiscal()
    self._prov_actualizar_estado_fiscal()
    if info['ok']:
        detalle = f"CUIT: {info['cuit']}\nCondición fiscal: {info['cond_iva']}"
        if info['advertencias']:
            detalle += '\n\n' + '\n'.join(info['advertencias'])
        messagebox.showinfo('Validación fiscal', detalle)
    else:
        messagebox.showwarning('Validación fiscal', '\n'.join(info['errores']))


def _crear_tab_proveedores(self):
    frame = tk.Frame(self.notebook)
    self.notebook.add(frame, text='Proveedores')

    self.prov_sel_norm = None
    self.prov_doc_pdf_tmp = ''
    self._prov_last_arca_cuit = ''

    top = tk.Frame(frame)
    top.pack(fill='x', padx=10, pady=6)
    tk.Label(top, text='Buscar').pack(side='left')
    self.prov_buscar_var = tk.StringVar(value='')
    try:
        self.prov_buscar_var.trace_add('write', lambda *_: self._prov_refrescar_lista())
    except Exception:
        pass
    tk.Entry(top, textvariable=self.prov_buscar_var, width=30).pack(side='left', padx=6)
    tk.Button(top, text='Mostrar todos', command=lambda: (self.prov_buscar_var.set(''), self._prov_refrescar_lista())).pack(side='left', padx=6)

    form = tk.LabelFrame(frame, text='Datos del proveedor')
    form.pack(fill='x', padx=10, pady=6)

    self.prov_nombre = tk.StringVar()
    self.prov_cuit = tk.StringVar()
    self.prov_tel = tk.StringVar()
    self.prov_dir = tk.StringVar()
    self.prov_loc = tk.StringVar()
    self.prov_prov = tk.StringVar()
    self.prov_email = tk.StringVar()
    self.prov_cond_iva = tk.StringVar(value='Responsable Inscripto')

    campos = [
        ('Nombre', self.prov_nombre, 26), ('CUIT', self.prov_cuit, 18), ('Cond. fiscal', self.prov_cond_iva, 22),
        ('Teléfono', self.prov_tel, 18), ('Dirección', self.prov_dir, 24), ('Localidad', self.prov_loc, 16),
        ('Provincia', self.prov_prov, 16), ('Email', self.prov_email, 24),
    ]
    for idx, (lbl, var, w) in enumerate(campos):
        tk.Label(form, text=lbl).grid(row=0, column=idx, sticky='w', padx=4)
        if lbl == 'Cond. fiscal':
            ttk.Combobox(form, textvariable=var, values=CONDICIONES_IVA_FISCALES, width=w, state='readonly').grid(row=1, column=idx, padx=4, sticky='w')
        else:
            ent = tk.Entry(form, textvariable=var, width=w)
            ent.grid(row=1, column=idx, padx=4, sticky='w')
            if lbl == 'CUIT':
                ent.bind('<FocusOut>', lambda _e: self._prov_cuit_focus_out())

    self.prov_fiscal_estado_var = tk.StringVar(value='Estado fiscal: -')
    self.prov_fiscal_estado_lbl = tk.Label(form, textvariable=self.prov_fiscal_estado_var, anchor='w')
    self.prov_fiscal_estado_lbl.grid(row=2, column=0, columnspan=5, sticky='w', padx=4, pady=(6, 0))
    tk.Button(form, text='Validar datos fiscales', command=self._prov_validar_click).grid(row=2, column=5, columnspan=2, sticky='w', padx=4, pady=(6, 0))

    self.prov_padron_estado_var = tk.StringVar(value='ARCA: sin consultar')
    self.prov_padron_estado_lbl = tk.Label(form, textvariable=self.prov_padron_estado_var, anchor='w')
    self.prov_padron_estado_lbl.grid(row=3, column=0, columnspan=5, sticky='w', padx=4, pady=(6, 0))
    self.prov_padron_btn = tk.Button(form, text='Consultar ARCA', command=self._prov_consultar_arca_click)
    self.prov_padron_btn.grid(row=3, column=5, columnspan=2, sticky='w', padx=4, pady=(6, 0))

    try:
        if not _padron_consulta_habilitada(_afip_cfg_padron(self)):
            self.prov_padron_btn.configure(text='ARCA pausada')
    except Exception:
        pass

    for var in (self.prov_nombre, self.prov_cuit, self.prov_email, self.prov_cond_iva):
        try:
            var.trace_add('write', self._prov_actualizar_estado_fiscal)
        except Exception:
            pass

    btnf = tk.Frame(frame)
    btnf.pack(fill='x', padx=10, pady=4)
    tk.Button(btnf, text='Agregar', command=self._prov_agregar).pack(side='left', padx=2)
    tk.Button(btnf, text='Modificar', command=self._prov_modificar).pack(side='left', padx=2)
    tk.Button(btnf, text='Eliminar', command=self._prov_eliminar).pack(side='left', padx=2)
    tk.Button(btnf, text='Limpiar formulario', command=self._prov_limpiar_form).pack(side='left', padx=(10, 2))

    main = tk.PanedWindow(frame, orient='horizontal', sashrelief='raised', bd=0)
    main.pack(fill='both', expand=True, padx=10, pady=10)

    left = tk.Frame(main)
    right = tk.Frame(main)
    try:
        main.add(left, minsize=360)
        main.add(right, minsize=520)
    except Exception:
        left.pack(side='left', fill='both', expand=True, padx=(0, 10))
        right.pack(side='left', fill='both', expand=True)

    prov_tree_wrap = tk.Frame(left)
    prov_tree_wrap.pack(fill='both', expand=True)

    self.prov_tree = ttk.Treeview(prov_tree_wrap, columns=('nombre', 'cuit', 'cond_iva'), show='headings', height=18)
    self.prov_tree.heading('nombre', text='PROVEEDOR')
    self.prov_tree.heading('cuit', text='CUIT')
    self.prov_tree.heading('cond_iva', text='COND. FISCAL')
    self.prov_tree.column('nombre', width=230, stretch=True)
    self.prov_tree.column('cuit', width=140, stretch=False)
    self.prov_tree.column('cond_iva', width=160, stretch=False)
    prov_vs = ttk.Scrollbar(prov_tree_wrap, orient='vertical', command=self.prov_tree.yview)
    prov_hs = ttk.Scrollbar(prov_tree_wrap, orient='horizontal', command=self.prov_tree.xview)
    self.prov_tree.configure(yscrollcommand=prov_vs.set, xscrollcommand=prov_hs.set)
    self.prov_tree.pack(side='left', fill='both', expand=True)
    prov_vs.pack(side='right', fill='y')
    prov_hs.pack(side='bottom', fill='x')
    self.prov_tree.bind('<<TreeviewSelect>>', lambda e: self._prov_on_select())

    self.prov_saldo_var = tk.StringVar(value='0,00')
    tk.Label(right, text='TOTAL ADEUDADO $:', font=('Segoe UI', 12, 'bold')).pack(anchor='w')
    self.prov_saldo_entry = tk.Entry(
        right,
        textvariable=self.prov_saldo_var,
        font=('Segoe UI', 16, 'bold'),
        fg='red',
        relief='flat',
        bd=0,
        highlightthickness=0,
        justify='left',
        width=18,
        readonlybackground=right.cget('bg'),
        state='readonly',
    )
    self.prov_saldo_entry.pack(anchor='w', pady=(0, 8))

    docf = tk.LabelFrame(right, text='Resúmenes / Facturas')
    docf.pack(fill='both', expand=True, pady=6)

    doc_top = tk.Frame(docf)
    doc_top.pack(fill='x', padx=6, pady=4)

    self.prov_doc_tipo = tk.StringVar(value='Factura')
    ttk.Combobox(doc_top, textvariable=self.prov_doc_tipo, values=['Factura', 'Resumen'], width=10, state='readonly').pack(side='left')

    tk.Label(doc_top, text='Fecha').pack(side='left', padx=(8, 2))
    self.prov_doc_fecha = tk.StringVar(value=self.prov_doc_fecha.get() if hasattr(self, 'prov_doc_fecha') else '')
    if not self.prov_doc_fecha.get():
        try:
            from gv_core_utils import hoy_str
            self.prov_doc_fecha.set(hoy_str())
        except Exception:
            self.prov_doc_fecha.set('')
    efd = tk.Entry(doc_top, textvariable=self.prov_doc_fecha, width=12)
    efd.pack(side='left')
    efd.bind('<Double-1>', lambda _e: self._open_date_picker(self.prov_doc_fecha))
    tk.Button(doc_top, text='📅', command=lambda: self._open_date_picker(self.prov_doc_fecha)).pack(side='left')

    tk.Label(doc_top, text='N°').pack(side='left', padx=(8, 2))
    self.prov_doc_nro = tk.StringVar(value='')
    tk.Entry(doc_top, textvariable=self.prov_doc_nro, width=14).pack(side='left')

    tk.Label(doc_top, text='Monto').pack(side='left', padx=(8, 2))
    self.prov_doc_monto = tk.StringVar(value='')
    from gv_core_utils import set_money_var
    prov_doc_monto_entry = tk.Entry(doc_top, textvariable=self.prov_doc_monto, width=12)
    prov_doc_monto_entry.pack(side='left')
    prov_doc_monto_entry.bind('<FocusOut>', lambda _e: set_money_var(self.prov_doc_monto))

    tk.Label(doc_top, text='Detalle').pack(side='left', padx=(8, 2))
    self.prov_doc_det = tk.StringVar(value='')
    tk.Entry(doc_top, textvariable=self.prov_doc_det, width=36).pack(side='left', padx=2)

    doc_btns = tk.Frame(docf)
    doc_btns.pack(fill='x', padx=6, pady=(0, 4))
    tk.Button(doc_btns, text='Agregar comprobante', width=20, command=self._prov_doc_agregar).pack(side='left', padx=(0, 6))
    tk.Button(doc_btns, text='Eliminar comprobante', width=20, command=self._prov_doc_eliminar).pack(side='left')

    self.prov_docs_tree = ttk.Treeview(docf, columns=('tipo', 'fecha', 'nro', 'monto', 'detalle', 'pdf'), show='headings', height=8)
    cols = [('tipo', 'TIPO', 80), ('fecha', 'FECHA', 90), ('nro', 'N°', 100), ('monto', 'MONTO', 110), ('detalle', 'DETALLE', 240), ('pdf', 'PDF', 260)]
    for c, t, w in cols:
        self.prov_docs_tree.heading(c, text=t)
        self.prov_docs_tree.column(c, width=w)
    vs1 = ttk.Scrollbar(docf, orient='vertical', command=self.prov_docs_tree.yview)
    self.prov_docs_tree.configure(yscrollcommand=vs1.set)
    self.prov_docs_tree.pack(side='left', fill='both', expand=True, padx=6, pady=6)
    vs1.pack(side='right', fill='y', pady=6)

    payf = tk.LabelFrame(right, text='Pagos a proveedor')
    payf.pack(fill='both', expand=True, pady=6)

    pay_top = tk.Frame(payf)
    pay_top.pack(fill='x', padx=6, pady=4)

    tk.Label(pay_top, text='Fecha').pack(side='left')
    from gv_core_utils import hoy_str
    self.prov_pago_fecha = tk.StringVar(value=hoy_str())
    epf = tk.Entry(pay_top, textvariable=self.prov_pago_fecha, width=12)
    epf.pack(side='left', padx=2)
    epf.bind('<Double-1>', lambda _e: self._open_date_picker(self.prov_pago_fecha))
    tk.Button(pay_top, text='📅', command=lambda: self._open_date_picker(self.prov_pago_fecha)).pack(side='left')

    tk.Label(pay_top, text='Forma').pack(side='left', padx=(8, 2))
    self.prov_pago_forma = tk.StringVar(value='Transferencia')
    ttk.Combobox(pay_top, textvariable=self.prov_pago_forma, values=['Transferencia', 'Efectivo', 'Otro'], width=14, state='readonly').pack(side='left')

    tk.Label(pay_top, text='Monto').pack(side='left', padx=(8, 2))
    self.prov_pago_monto = tk.StringVar(value='')
    prov_pago_monto_entry = tk.Entry(pay_top, textvariable=self.prov_pago_monto, width=12)
    prov_pago_monto_entry.pack(side='left')
    prov_pago_monto_entry.bind('<FocusOut>', lambda _e: set_money_var(self.prov_pago_monto))

    tk.Label(pay_top, text='Detalle').pack(side='left', padx=(8, 2))
    self.prov_pago_det = tk.StringVar(value='')
    tk.Entry(pay_top, textvariable=self.prov_pago_det, width=36).pack(side='left', padx=2)

    btns = tk.Frame(payf)
    btns.pack(fill='x', padx=6, pady=(0, 4))
    btn_row1 = tk.Frame(btns)
    btn_row1.pack(fill='x', anchor='w')
    btn_row2 = tk.Frame(btns)
    btn_row2.pack(fill='x', anchor='w', pady=(2, 0))
    tk.Button(btn_row1, text='Usar cheque pendiente', command=self._prov_pago_usar_cheque).pack(side='left')
    tk.Button(btn_row2, text='Ingresar pago', command=self._prov_pago_agregar).pack(side='left')
    tk.Button(btn_row2, text='Eliminar pago', command=self._prov_pago_eliminar).pack(side='left', padx=6)

    self.prov_pagos_tree = ttk.Treeview(payf, columns=('fecha', 'forma', 'monto', 'detalle', 'ref'), show='headings', height=7)
    cols2 = [('fecha', 'FECHA', 90), ('forma', 'FORMA', 120), ('monto', 'MONTO', 110), ('detalle', 'DETALLE', 260), ('ref', 'REF', 260)]
    for c, t, w in cols2:
        self.prov_pagos_tree.heading(c, text=t)
        self.prov_pagos_tree.column(c, width=w)
    vs2 = ttk.Scrollbar(payf, orient='vertical', command=self.prov_pagos_tree.yview)
    self.prov_pagos_tree.configure(yscrollcommand=vs2.set)
    self.prov_pagos_tree.pack(side='left', fill='both', expand=True, padx=6, pady=6)
    vs2.pack(side='right', fill='y', pady=6)

    self._prov_refrescar_lista()
    self._prov_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._prov_actualizar_estado_padron(_txt, _col)


def _prov_refrescar_lista(self):
    texto = (self.prov_buscar_var.get() or '').strip().lower()
    try:
        self.prov_tree.delete(*self.prov_tree.get_children())
    except Exception:
        return

    registros = []
    try:
        if hasattr(self, '_repo_load_proveedores'):
            repo_data = self._repo_load_proveedores()
            if isinstance(repo_data, dict):
                self.provdb = repo_data
                registros = list(repo_data.get('proveedores', []) or [])
    except Exception:
        registros = []
    if not registros:
        registros = list(getattr(self, 'proveedores', []) or [])
    if not registros and isinstance(getattr(self, 'provdb', None), dict):
        registros = list(self.provdb.get('proveedores', []) or [])

    registros = [r for r in registros if isinstance(r, dict)]
    for row in registros:
        _prov_key_for_record(row, ensure=True)
    try:
        self.proveedores = list(registros)
    except Exception:
        pass
    try:
        if isinstance(getattr(self, 'provdb', None), dict):
            self.provdb['proveedores'] = list(registros)
    except Exception:
        pass

    try:
        registros = self._ordenar_registros_por_nombre(registros)
    except Exception:
        try:
            registros = sorted(registros, key=lambda p: str(p.get('nombre', '')).lower())
        except Exception:
            pass

    cargados = 0
    selected_key = str(getattr(self, 'prov_sel_norm', '') or '').strip()
    selected_iid = None
    for p in registros:
        nombre = str(p.get('nombre', '') or '')
        cuit = str(p.get('cuit', '') or '')
        cond_iva = str(p.get('cond_iva', p.get('condicion_iva', '')) or '')
        if texto and (texto not in nombre.lower() and texto not in cuit.lower() and texto not in cond_iva.lower()):
            continue
        iid = _prov_key_for_record(p, ensure=True) or f'prov_fila_{cargados + 1}'
        try:
            self.prov_tree.insert('', 'end', iid=iid, values=(nombre, cuit, cond_iva))
        except Exception:
            self.prov_tree.insert('', 'end', values=(nombre, cuit, cond_iva))
            iid = None
        if selected_key and iid == selected_key:
            selected_iid = iid
        cargados += 1

    try:
        self.prov_tree.update_idletasks()
        if selected_iid:
            self.prov_tree.selection_set(selected_iid)
            self.prov_tree.focus(selected_iid)
            self.prov_tree.see(selected_iid)
        elif cargados > 0:
            first = self.prov_tree.get_children()[0]
            self.prov_tree.see(first)
    except Exception:
        pass


def _prov_on_select(self):
    sel = self.prov_tree.selection()
    if not sel:
        return
    key = str(sel[0] or '').strip()
    vals = self.prov_tree.item(sel[0], 'values')
    if not vals and not key:
        return
    self.prov_sel_norm = key or solo_digitos(str(vals[1]))
    p = _prov_find_by_key(self, self.prov_sel_norm)
    if not p:
        return
    self.prov_nombre.set(p.get('nombre', ''))
    self.prov_cuit.set(p.get('cuit', ''))
    self.prov_cond_iva.set(cond_iva_normalizar(p.get('cond_iva', 'Responsable Inscripto')) or 'Responsable Inscripto')
    self.prov_tel.set(p.get('telefono', ''))
    self.prov_dir.set(p.get('direccion', ''))
    self.prov_loc.set(p.get('localidad', ''))
    self.prov_prov.set(p.get('provincia', ''))
    self.prov_email.set(p.get('email', ''))
    self._prov_refrescar_detalle()
    self._prov_last_arca_cuit = self.prov_sel_norm
    self._prov_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self, registro_cargado=True)
    self._prov_actualizar_estado_padron(_txt, _col)


def _prov_limpiar_form(self):
    self.prov_sel_norm = None
    self.prov_nombre.set('')
    self.prov_cuit.set('')
    self.prov_cond_iva.set('Responsable Inscripto')
    self.prov_tel.set('')
    self.prov_dir.set('')
    self.prov_loc.set('')
    self.prov_prov.set('')
    self.prov_email.set('')
    self.prov_doc_pdf_tmp = ''
    self._prov_last_arca_cuit = ''
    try:
        self.prov_tree.selection_remove(self.prov_tree.selection())
    except Exception:
        pass
    self._prov_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._prov_actualizar_estado_padron(_txt, _col)


def _prov_agregar(self):
    info = self._prov_estado_fiscal()
    if not info['ok']:
        messagebox.showwarning('Proveedores', '\n'.join(info['errores']))
        return
    cuit_norm = solo_digitos(info['cuit'])
    if cuit_norm and any(solo_digitos(p.get('cuit', '')) == cuit_norm for p in self.proveedores):
        messagebox.showwarning('Proveedores', 'Ese proveedor ya existe.')
        return
    nuevo = {
        'nombre': info['nombre'],
        'cuit': info['cuit'],
        'cond_iva': info['cond_iva'] or 'Responsable Inscripto',
        'telefono': self.prov_tel.get().strip(),
        'direccion': self.prov_dir.get().strip(),
        'localidad': self.prov_loc.get().strip(),
        'provincia': self.prov_prov.get().strip(),
        'email': info['email'],
    }
    _prov_key_for_record(nuevo, ensure=True)
    self.proveedores.append(nuevo)
    self._save_proveedores()
    try:
        self._cp_refrescar_proveedores_combo()
    except Exception:
        pass
    self._prov_refrescar_lista()
    self._prov_limpiar_form()


def _prov_modificar(self):
    if not self.prov_sel_norm:
        messagebox.showinfo('Proveedores', 'Seleccioná un proveedor.')
        return
    info = self._prov_estado_fiscal()
    if not info['ok']:
        messagebox.showwarning('Proveedores', '\n'.join(info['errores']))
        return
    p = _prov_find_by_key(self, self.prov_sel_norm)
    if not p:
        return
    nuevo_norm = info.get('cuit_norm') or _prov_key_for_record(p, ensure=True)
    if info.get('cuit_norm') and nuevo_norm != self.prov_sel_norm and any(_prov_key_for_record(x, ensure=False) == nuevo_norm for x in self.proveedores if x is not p):
        messagebox.showwarning('Proveedores', 'Ese proveedor ya existe.')
        return
    p.update({
        'nombre': info['nombre'],
        'cuit': info['cuit'],
        'cond_iva': info['cond_iva'] or 'Responsable Inscripto',
        'telefono': self.prov_tel.get().strip(),
        'direccion': self.prov_dir.get().strip(),
        'localidad': self.prov_loc.get().strip(),
        'provincia': self.prov_prov.get().strip(),
        'email': info['email'],
    })
    if not info.get('cuit_norm'):
        _prov_key_for_record(p, ensure=True)
    if nuevo_norm != self.prov_sel_norm:
        try:
            data = self.provdb.setdefault('data', {})
            viejo = data.pop(self.prov_sel_norm, None)
            if viejo is not None:
                data.setdefault(nuevo_norm, viejo)
        except Exception:
            pass
        self.prov_sel_norm = nuevo_norm
    self._save_proveedores()
    try:
        self._cp_refrescar_proveedores_combo()
    except Exception:
        pass
    self._prov_refrescar_lista()
    self._prov_actualizar_estado_fiscal()


def _prov_eliminar(self):
    key = str(getattr(self, 'prov_sel_norm', '') or '').strip()
    if not key:
        try:
            sel = self.prov_tree.selection()
        except Exception:
            sel = ()
        if sel:
            key = str(sel[0] or '').strip()
            self.prov_sel_norm = key
    if not key:
        messagebox.showinfo('Proveedores', 'Seleccioná un proveedor.')
        return
    obj = _prov_find_by_key(self, key)
    if not obj:
        messagebox.showinfo('Proveedores', 'Seleccioná un proveedor válido.')
        return
    nombre = str(obj.get('nombre', '') or '').strip()
    pregunta = '¿Eliminar este proveedor?'
    if nombre:
        pregunta = f'¿Eliminar este proveedor?\n\n{nombre}'
    if not messagebox.askyesno('Proveedores', pregunta):
        return
    originales = list(getattr(self, 'proveedores', []) or [])
    self.proveedores = [x for x in originales if _prov_key_for_record(x, ensure=False) != key]
    if len(self.proveedores) == len(originales):
        messagebox.showinfo('Proveedores', 'No se pudo eliminar el proveedor seleccionado.')
        return
    try:
        self.provdb.setdefault('data', {}).pop(key, None)
    except Exception:
        pass
    self.prov_sel_norm = None
    self._save_proveedores()
    try:
        self._cp_refrescar_proveedores_combo()
    except Exception:
        pass
    self._prov_refrescar_lista()
    try:
        self.prov_docs_tree.delete(*self.prov_docs_tree.get_children())
        self.prov_pagos_tree.delete(*self.prov_pagos_tree.get_children())
    except Exception:
        pass
    try:
        self.prov_saldo_var.set('0,00')
    except Exception:
        pass
    self._prov_limpiar_form()


def _fac_validar_cliente_fiscal(self, cli: dict) -> tuple[bool, str]:
    try:
        if self._fact_is_cf(cli):
            return True, ''
    except Exception:
        return True, ''
    info = validar_datos_fiscales_basicos(
        nombre=(cli or {}).get('nombre', ''),
        cuit=(cli or {}).get('cuit', ''),
        cond_iva=(cli or {}).get('cond_iva', ''),
        email=(cli or {}).get('email', ''),
    )
    if info['ok']:
        return True, ''
    return False, '\n'.join(info['errores'])


def _fac_emitir_y_guardar(self):
    cli = self._fac_get_selected_cliente()
    ok, detalle = self._fac_validar_cliente_fiscal(cli)
    if not ok:
        messagebox.showwarning('Factura', 'El cliente seleccionado no tiene datos fiscales válidos para emitir.\n\n' + detalle)
        return
    return _ORIG_FAC_EMITIR(self)


def bind_fiscal_methods(cls):
    global _ORIG_FAC_EMITIR
    if _ORIG_FAC_EMITIR is None:
        _ORIG_FAC_EMITIR = getattr(cls, '_fac_emitir_y_guardar', None)
    cls._cli_estado_fiscal = _cli_estado_fiscal
    cls._cli_actualizar_estado_fiscal = _cli_actualizar_estado_fiscal
    cls._cli_validar_click = _cli_validar_click
    cls._cli_aplicar_datos_arca = _cli_aplicar_datos_arca
    cls._cli_actualizar_estado_padron = _cli_actualizar_estado_padron
    cls._cli_consultar_arca_click = _cli_consultar_arca_click
    cls._cli_cuit_focus_out = _cli_cuit_focus_out
    cls._cli_context_menu_invocar = _cli_context_menu_invocar
    cls._cli_mostrar_context_menu = _cli_mostrar_context_menu
    cls._cli_crear_context_menu = _cli_crear_context_menu
    cls._crear_tab_clientes = _crear_tab_clientes_pro16af
    cls._cli_refrescar_tabla = _cli_refrescar_tabla
    cls._cli_limpiar_form = _cli_limpiar_form
    cls._cli_on_select = _cli_on_select
    cls._cli_agregar = _cli_agregar
    cls._cli_guardar = _cli_guardar
    cls._cli_eliminar = _cli_eliminar
    cls._cli_key_for_record = _cli_key_for_record
    cls._cli_find_by_key = _cli_find_by_key
    cls._save_proveedores = _save_proveedores
    cls._sync_proveedores_excel = _sync_proveedores_excel
    cls._prov_estado_fiscal = _prov_estado_fiscal
    cls._prov_actualizar_estado_fiscal = _prov_actualizar_estado_fiscal
    cls._prov_validar_click = _prov_validar_click
    cls._prov_aplicar_datos_arca = _prov_aplicar_datos_arca
    cls._prov_actualizar_estado_padron = _prov_actualizar_estado_padron
    cls._prov_consultar_arca_click = _prov_consultar_arca_click
    cls._prov_cuit_focus_out = _prov_cuit_focus_out
    cls._crear_tab_proveedores = _crear_tab_proveedores
    cls._prov_refrescar_lista = _prov_refrescar_lista
    cls._prov_on_select = _prov_on_select
    cls._prov_limpiar_form = _prov_limpiar_form
    cls._prov_agregar = _prov_agregar
    cls._prov_modificar = _prov_modificar
    cls._prov_eliminar = _prov_eliminar
    cls._prov_key_for_record = _prov_key_for_record
    cls._prov_find_by_key = _prov_find_by_key
    cls._fac_validar_cliente_fiscal = _fac_validar_cliente_fiscal
    if _ORIG_FAC_EMITIR is not None:
        cls._fac_emitir_y_guardar = _fac_emitir_y_guardar


# ==============================
# PRO_16 - Clientes barra + menú contextual real sobre gv_core_fiscal
# ==============================

def _cli_context_menu_invocar(self, accion: str):
    acc = str(accion or '').strip().upper()
    tree = getattr(self, 'cli_tree', None)
    try:
        sel = tree.selection() if tree is not None else ()
    except Exception:
        sel = ()
    if acc == 'MODIFICAR':
        if not sel:
            messagebox.showinfo('Clientes', 'Seleccioná un cliente.')
            return
        try:
            self._cli_on_select()
        except Exception:
            pass
        return
    if acc == 'ELIMINAR':
        if not sel:
            messagebox.showinfo('Clientes', 'Seleccioná un cliente.')
            return
        try:
            self._cli_on_select()
        except Exception:
            pass
        return self._cli_eliminar()
    if acc == 'NUEVO':
        return self._cli_agregar()
    if acc == 'GUARDAR':
        return self._cli_guardar()
    if acc == 'LIMPIAR_FORM':
        return self._cli_limpiar_form()
    if acc == 'MOSTRAR_TODOS':
        return self._cli_mostrar_todos()
    if acc == 'LIMPIAR_BUSQUEDA':
        return self._cli_limpiar_busqueda()
    if acc == 'VALIDAR_FISCAL':
        return self._cli_validar_click()
    if acc == 'CONSULTAR_ARCA':
        return self._cli_consultar_arca_click()
    return None


def _cli_mostrar_context_menu(self, event=None):
    tree = getattr(self, 'cli_tree', None)
    menu = getattr(self, '_cli_context_menu', None)
    if tree is None or menu is None:
        return 'break'
    try:
        rowid = tree.identify_row(event.y)
    except Exception:
        rowid = ''
    if rowid:
        try:
            tree.selection_set(rowid)
            tree.focus(rowid)
            tree.see(rowid)
        except Exception:
            pass
        try:
            self._cli_on_select()
        except Exception:
            pass
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        try:
            menu.grab_release()
        except Exception:
            pass
    return 'break'


def _cli_crear_context_menu(self):
    tree = getattr(self, 'cli_tree', None)
    if tree is None:
        return
    try:
        old = getattr(self, '_cli_context_menu', None)
        if old is not None:
            old.destroy()
    except Exception:
        pass
    menu = tk.Menu(tree, tearoff=0)
    menu.add_command(label='Modificar cliente...', command=lambda: self._cli_context_menu_invocar('MODIFICAR'))
    menu.add_command(label='Eliminar cliente', command=lambda: self._cli_context_menu_invocar('ELIMINAR'))
    self._cli_context_menu = menu
    try:
        tree.bind('<Button-3>', self._cli_mostrar_context_menu)
    except Exception:
        pass
    try:
        tree.bind('<Control-Button-1>', self._cli_mostrar_context_menu)
    except Exception:
        pass
    try:
        tree.bind('<Double-1>', lambda _e: self._cli_context_menu_invocar('MODIFICAR'))
    except Exception:
        pass


def _crear_tab_clientes_pro16af(self):
    frame = tk.Frame(self.notebook)
    self._tab_clientes = frame
    self.notebook.add(frame, text='Clientes')

    top = tk.Frame(frame)
    top.pack(fill='x', padx=10, pady=(8, 4))

    fila1 = tk.Frame(top)
    fila1.pack(fill='x', pady=(0, 2))
    tk.Label(fila1, text='Buscar por').pack(side='left')
    cb = ttk.Combobox(
        fila1,
        textvariable=self.cli_buscar_por,
        values=['Todos', 'Nombre', 'CUIT', 'Teléfono', 'Dirección', 'Localidad', 'Provincia', 'Cond. IVA'],
        width=12,
        state='readonly',
    )
    cb.pack(side='left', padx=6)
    cb.bind('<<ComboboxSelected>>', lambda e: self._cli_filtrar())

    tk.Label(fila1, text='Texto').pack(side='left')
    try:
        self.cli_buscar_var.trace_add('write', lambda *_: self._cli_filtrar())
    except Exception:
        pass
    tk.Entry(fila1, textvariable=self.cli_buscar_var, width=35).pack(side='left', padx=6)

    barra = tk.Frame(top)
    barra.pack(fill='x', pady=(0, 4))
    self._clientes_toolbar = barra

    def _mk_menu(parent, text_menu, items, *, padx=(0, 4)):
        mb = ttk.Menubutton(parent, text=text_menu)
        menu = tk.Menu(mb, tearoff=0)
        for item in items:
            if item is None:
                menu.add_separator()
                continue
            label, command = item
            menu.add_command(label=label, command=command)
        mb.configure(menu=menu)
        mb.pack(side='left', padx=padx)
        return mb

    _mk_menu(barra, 'Cliente', [
        ('Nuevo cliente', lambda: self._cli_context_menu_invocar('NUEVO')),
        ('Guardar cambios', lambda: self._cli_context_menu_invocar('GUARDAR')),
        ('Limpiar formulario', lambda: self._cli_context_menu_invocar('LIMPIAR_FORM')),
    ])
    _mk_menu(barra, 'Fiscal', [
        ('Validar datos fiscales', lambda: self._cli_context_menu_invocar('VALIDAR_FISCAL')),
        ('Consultar ARCA', lambda: self._cli_context_menu_invocar('CONSULTAR_ARCA')),
    ])
    _mk_menu(barra, 'Listado', [
        ('Mostrar todos', lambda: self._cli_context_menu_invocar('MOSTRAR_TODOS')),
        ('Limpiar búsqueda', lambda: self._cli_context_menu_invocar('LIMPIAR_BUSQUEDA')),
        None,
        ('Modificar cliente seleccionado...', lambda: self._cli_context_menu_invocar('MODIFICAR')),
        ('Eliminar cliente seleccionado', lambda: self._cli_context_menu_invocar('ELIMINAR')),
    ], padx=(0, 0))

    try:
        self.cli_hint_var = tk.StringVar(value='Clic secundario sobre un cliente: modificar o eliminar.')
        tk.Label(top, textvariable=self.cli_hint_var, anchor='w').pack(fill='x', pady=(0, 2))
    except Exception:
        pass

    form = tk.Frame(frame)
    form.pack(fill='x', padx=10, pady=6)

    campos_cli = [
        ('Nombre', self.cli_nombre, 30),
        ('CUIT', self.cli_cuit, 18),
        ('Teléfono', self.cli_tel, 18),
        ('Dirección', self.cli_dir, 32),
        ('Localidad', self.cli_localidad, 18),
        ('Provincia', self.cli_provincia, 18),
    ]
    for idx, (lbl, var, ancho) in enumerate(campos_cli):
        tk.Label(form, text=lbl).grid(row=0, column=idx, sticky='w')
        ent = tk.Entry(form, textvariable=var, width=ancho)
        ent.grid(row=1, column=idx, padx=4, sticky='w')
        if lbl == 'CUIT':
            ent.bind('<FocusOut>', lambda _e: self._cli_cuit_focus_out())

    tk.Label(form, text='Cond. fiscal').grid(row=2, column=0, sticky='w', pady=(6, 0))
    ttk.Combobox(
        form,
        textvariable=self.cli_cond_iva,
        values=CONDICIONES_IVA_FISCALES,
        width=22,
        state='readonly',
    ).grid(row=3, column=0, padx=4, sticky='w')

    tk.Label(form, text='Email').grid(row=2, column=1, sticky='w', pady=(6, 0))
    tk.Entry(form, textvariable=self.cli_email, width=30).grid(row=3, column=1, columnspan=2, padx=4, sticky='we')

    if not hasattr(self, 'cli_fiscal_estado_var'):
        self.cli_fiscal_estado_var = tk.StringVar(value='Estado fiscal: -')
    self.cli_fiscal_estado_lbl = tk.Label(form, textvariable=self.cli_fiscal_estado_var, anchor='w')
    self.cli_fiscal_estado_lbl.grid(row=3, column=3, columnspan=2, sticky='w', padx=(10, 4))

    if not hasattr(self, 'cli_padron_estado_var'):
        self.cli_padron_estado_var = tk.StringVar(value='ARCA: sin consultar')
    self.cli_padron_estado_lbl = tk.Label(form, textvariable=self.cli_padron_estado_var, anchor='w')
    self.cli_padron_estado_lbl.grid(row=4, column=0, columnspan=5, sticky='w', padx=4, pady=(6, 0))

    cont = tk.Frame(frame)
    cont.pack(fill='both', expand=True, padx=10, pady=10)

    self.cli_tree = ttk.Treeview(cont, columns=('nombre', 'cuit', 'cond_iva', 'tel', 'dir', 'loc', 'prov'), show='headings')
    for col, txt, w in [
        ('nombre', 'Nombre', 220), ('cuit', 'CUIT', 150), ('cond_iva', 'Cond. fiscal', 170), ('tel', 'Teléfono', 130),
        ('dir', 'Dirección', 320), ('loc', 'Localidad', 150), ('prov', 'Provincia', 140)
    ]:
        self.cli_tree.heading(col, text=txt)
        self.cli_tree.column(col, width=w)

    vsb = ttk.Scrollbar(cont, orient='vertical', command=self.cli_tree.yview)
    self.cli_tree.configure(yscrollcommand=vsb.set)
    self.cli_tree.pack(side='left', fill='both', expand=True)
    vsb.pack(side='right', fill='y')

    self.cli_tree.bind('<<TreeviewSelect>>', self._cli_on_select)
    self._cli_crear_context_menu()
    self._cli_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._cli_actualizar_estado_padron(_txt, _col)
    self._cli_refrescar_tabla()


# ==============================
# PRO_16 - FIX V119UR2
# Clientes: autocompletar datos por CUIT desde ARCA/AFIP sin bloquear UI
# ==============================

def _v119ur2_padron_log(msg: str):
    try:
        carpeta = os.path.join(BASE_DIR, 'LOGS', 'CRASH')
        os.makedirs(carpeta, exist_ok=True)
        path = os.path.join(carpeta, 'clientes_padron_arca_v119ur2.txt')
        with open(path, 'a', encoding='utf-8', errors='ignore') as f:
            f.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {msg}\n")
    except Exception:
        pass


def _padron_consulta_habilitada(cfg: dict | None) -> bool:
    """V119UR2: la consulta queda disponible por defecto si AFIP ya está configurado.

    Se puede desactivar explícitamente con padron_enabled=false en afip_config.json.
    """
    data = dict(cfg or {})
    if 'padron_enabled' in data:
        val = data.get('padron_enabled')
        if isinstance(val, str):
            return val.strip().lower() in ('1', 'true', 'si', 'sí', 'yes', 'on')
        return bool(val)
    return bool(str(data.get('cuit_emisor', '') or '').strip() and str(data.get('cert_path', '') or '').strip() and str(data.get('key_path', '') or '').strip())


def _padron_auto_clientes_habilitado(cfg: dict | None) -> bool:
    data = dict(cfg or {})
    val = data.get('padron_autocompletar_clientes', True)
    if isinstance(val, str):
        return val.strip().lower() in ('1', 'true', 'si', 'sí', 'yes', 'on')
    return bool(val)


def _padron_texto_pausado() -> str:
    return (
        'La consulta online a ARCA/AFIP está desactivada en afip_config.json. '
        'Para activarla agregá o cambiá "padron_enabled": true. '
        'También necesitás tener autorizado el servicio ws_sr_constancia_inscripcion para el certificado digital.'
    )


def _padron_estado_reposo(self, *, registro_cargado: bool = False) -> tuple[str, str]:
    cfg = _afip_cfg_padron(self)
    if not _padron_consulta_habilitada(cfg):
        return 'ARCA: consulta desactivada', '#8a6d1d'
    return ('ARCA: registro cargado' if registro_cargado else 'ARCA: listo para consultar por CUIT', '#555555')


def _v119ur2_campos_cliente_con_datos(self) -> list[str]:
    campos = []
    try:
        if self.cli_nombre.get().strip():
            campos.append('Nombre')
        if self.cli_dir.get().strip():
            campos.append('Dirección')
        if self.cli_localidad.get().strip():
            campos.append('Localidad')
        if self.cli_provincia.get().strip():
            campos.append('Provincia')
        if self.cli_cond_iva.get().strip() and self.cli_cond_iva.get().strip() != 'Consumidor Final':
            campos.append('Condición fiscal')
    except Exception:
        pass
    return campos


def _v119ur2_cli_aplicar_resultado_arca(self, data: dict, *, automatico: bool = False):
    if not isinstance(data, dict):
        return
    try:
        campos_con_datos = _v119ur2_campos_cliente_con_datos(self)
        solo_vacios = bool(automatico and campos_con_datos)
        if (not automatico) and campos_con_datos:
            msg = (
                'El cliente ya tiene datos cargados:\n\n- ' + '\n- '.join(campos_con_datos) +
                '\n\n¿Querés reemplazarlos con los datos encontrados en ARCA/AFIP?\n\n'
                'Elegí "No" para completar solo los campos vacíos.'
            )
            if not messagebox.askyesno('ARCA/AFIP', msg):
                solo_vacios = True
        self._cli_aplicar_datos_arca(data, solo_vacios=solo_vacios)
        self._cli_last_arca_cuit = solo_digitos(data.get('cuit') or self.cli_cuit.get())
        self._cli_actualizar_estado_padron('ARCA: ' + _padron_info_resumida(data), '#1f7a1f')
        if not automatico:
            detalle = _padron_info_resumida(data)
            errores = data.get('errores') or []
            if errores:
                detalle += '\n\nAvisos del padrón:\n' + '\n'.join(str(x) for x in errores if str(x).strip())
            messagebox.showinfo('ARCA/AFIP', detalle)
    except Exception as exc:
        _v119ur2_padron_log(f'ERROR aplicar resultado cliente: {exc!r}')
        try:
            self._cli_actualizar_estado_padron(f'ARCA: error aplicando datos: {exc}', '#8a6d1d')
        except Exception:
            pass


def _v119ur2_cli_poll_padron(self, q, cuit: str, automatico: bool):
    try:
        result = q.get_nowait()
    except queue.Empty:
        try:
            self.after(250, lambda: _v119ur2_cli_poll_padron(self, q, cuit, automatico))
        except Exception:
            pass
        return
    try:
        self._cli_padron_consulta_en_curso = False
        if hasattr(self, 'cli_padron_btn'):
            try:
                self.cli_padron_btn.configure(state='normal')
            except Exception:
                pass
        ok, payload = result
        if ok:
            _v119ur2_cli_aplicar_resultado_arca(self, payload, automatico=automatico)
        else:
            msg = str(payload or 'No se pudo consultar ARCA/AFIP.').strip()
            self._cli_actualizar_estado_padron(f'ARCA: {msg}', '#8a6d1d')
            if not automatico:
                messagebox.showwarning('ARCA/AFIP', msg)
            _v119ur2_padron_log(f'Consulta cliente {cuit}: ERROR {msg}')
    except Exception as exc:
        _v119ur2_padron_log(f'ERROR poll cliente {cuit}: {exc!r}')
        try:
            self._cli_actualizar_estado_padron(f'ARCA: {exc}', '#8a6d1d')
        except Exception:
            pass


def _cli_consultar_arca_click(self, *, silencioso: bool = False, automatico: bool = False):
    """Consulta padrón ARCA/AFIP en hilo secundario para no congelar Tkinter."""
    cuit = solo_digitos(self.cli_cuit.get())
    if len(cuit) != 11:
        if not silencioso and not automatico:
            messagebox.showwarning('ARCA/AFIP', 'Primero cargá un CUIT válido de 11 dígitos.')
        self._cli_actualizar_estado_padron('ARCA: CUIT incompleto', '#8a6d1d')
        return None
    status = _afip_cfg_disponible_padron(self)
    if not status['ok']:
        detalle = str(status.get('detalle') or 'ARCA/AFIP sin configurar.').strip()
        if not silencioso and not automatico:
            messagebox.showinfo('ARCA/AFIP', detalle)
        self._cli_actualizar_estado_padron('ARCA: consulta desactivada' if status.get('disabled') else 'ARCA: sin configurar/autorización', '#8a6d1d')
        _v119ur2_padron_log(f'Consulta cliente {cuit}: no disponible: {detalle}')
        return None
    if getattr(self, '_cli_padron_consulta_en_curso', False):
        self._cli_actualizar_estado_padron('ARCA: consulta en curso...', '#1f4e79')
        return None
    self._cli_padron_consulta_en_curso = True
    env_txt = str(status.get('cfg', {}).get('env', 'HOMOLOGACION') or 'HOMOLOGACION').upper()
    self._cli_actualizar_estado_padron(f'ARCA: consultando CUIT {cuit_formatear(cuit)} en {env_txt}...', '#1f4e79')
    if hasattr(self, 'cli_padron_btn'):
        try:
            self.cli_padron_btn.configure(state='disabled')
        except Exception:
            pass
    q = queue.Queue(maxsize=1)

    def worker():
        try:
            data = _padron_consultar_arca(self, cuit)
            q.put((True, data))
        except Exception as exc:
            q.put((False, str(exc)))

    try:
        th = threading.Thread(target=worker, name='clientes_padron_arca_v119ur2', daemon=True)
        th.start()
        self.after(250, lambda: _v119ur2_cli_poll_padron(self, q, cuit, automatico))
    except Exception as exc:
        self._cli_padron_consulta_en_curso = False
        if hasattr(self, 'cli_padron_btn'):
            try:
                self.cli_padron_btn.configure(state='normal')
            except Exception:
                pass
        self._cli_actualizar_estado_padron(f'ARCA: {exc}', '#8a6d1d')
        if not silencioso and not automatico:
            messagebox.showwarning('ARCA/AFIP', str(exc))
    return None


def _cli_cuit_focus_out(self):
    self.cli_cuit.set(cuit_formatear(self.cli_cuit.get()))
    self._cli_actualizar_estado_fiscal()
    cuit = solo_digitos(self.cli_cuit.get())
    cfg = _afip_cfg_padron(self)
    if not _padron_consulta_habilitada(cfg):
        self._cli_actualizar_estado_padron('ARCA: consulta desactivada', '#8a6d1d')
        return
    if len(cuit) != 11:
        self._cli_actualizar_estado_padron('ARCA: sin consultar', '#555555')
        return
    if getattr(self, '_cli_last_arca_cuit', '') == cuit:
        self._cli_actualizar_estado_padron('ARCA: datos ya consultados para este CUIT', '#555555')
        return
    self._cli_actualizar_estado_padron('ARCA: consultará automáticamente...', '#555555')
    if _padron_auto_clientes_habilitado(cfg):
        try:
            viejo_after = getattr(self, '_cli_padron_after_id', None)
            if viejo_after:
                self.after_cancel(viejo_after)
        except Exception:
            pass
        try:
            self._cli_padron_after_id = self.after(700, lambda: self._cli_consultar_arca_click(silencioso=True, automatico=True))
        except Exception:
            pass


def _crear_tab_clientes_pro16af(self):
    frame = tk.Frame(self.notebook)
    self._tab_clientes = frame
    self.notebook.add(frame, text='Clientes')

    top = tk.Frame(frame)
    top.pack(fill='x', padx=10, pady=(8, 4))

    fila1 = tk.Frame(top)
    fila1.pack(fill='x', pady=(0, 2))
    tk.Label(fila1, text='Buscar por').pack(side='left')
    cb = ttk.Combobox(
        fila1,
        textvariable=self.cli_buscar_por,
        values=['Todos', 'Nombre', 'CUIT', 'Teléfono', 'Dirección', 'Localidad', 'Provincia', 'Cond. IVA'],
        width=12,
        state='readonly',
    )
    cb.pack(side='left', padx=6)
    cb.bind('<<ComboboxSelected>>', lambda e: self._cli_filtrar())

    tk.Label(fila1, text='Texto').pack(side='left')
    try:
        self.cli_buscar_var.trace_add('write', lambda *_: self._cli_filtrar())
    except Exception:
        pass
    tk.Entry(fila1, textvariable=self.cli_buscar_var, width=35).pack(side='left', padx=6)

    barra = tk.Frame(top)
    barra.pack(fill='x', pady=(0, 4))
    self._clientes_toolbar = barra

    def _mk_menu(parent, text_menu, items, *, padx=(0, 4)):
        mb = ttk.Menubutton(parent, text=text_menu)
        menu = tk.Menu(mb, tearoff=0)
        for item in items:
            if item is None:
                menu.add_separator()
                continue
            label, command = item
            menu.add_command(label=label, command=command)
        mb.configure(menu=menu)
        mb.pack(side='left', padx=padx)
        return mb

    _mk_menu(barra, 'Cliente', [
        ('Nuevo cliente', lambda: self._cli_context_menu_invocar('NUEVO')),
        ('Guardar cambios', lambda: self._cli_context_menu_invocar('GUARDAR')),
        ('Limpiar formulario', lambda: self._cli_context_menu_invocar('LIMPIAR_FORM')),
    ])
    _mk_menu(barra, 'Fiscal', [
        ('Validar datos fiscales', lambda: self._cli_context_menu_invocar('VALIDAR_FISCAL')),
        ('Consultar ARCA/AFIP ahora', lambda: self._cli_context_menu_invocar('CONSULTAR_ARCA')),
    ])
    _mk_menu(barra, 'Listado', [
        ('Mostrar todos', lambda: self._cli_context_menu_invocar('MOSTRAR_TODOS')),
        ('Limpiar búsqueda', lambda: self._cli_context_menu_invocar('LIMPIAR_BUSQUEDA')),
        None,
        ('Modificar cliente seleccionado...', lambda: self._cli_context_menu_invocar('MODIFICAR')),
        ('Eliminar cliente seleccionado', lambda: self._cli_context_menu_invocar('ELIMINAR')),
    ], padx=(0, 0))

    try:
        self.cli_hint_var = tk.StringVar(value='Al cargar un CUIT válido, Clientes consulta ARCA/AFIP sin congelar la pantalla y completa los datos disponibles.')
        tk.Label(top, textvariable=self.cli_hint_var, anchor='w').pack(fill='x', pady=(0, 2))
    except Exception:
        pass

    form = tk.Frame(frame)
    form.pack(fill='x', padx=10, pady=6)

    campos_cli = [
        ('Nombre', self.cli_nombre, 30),
        ('CUIT', self.cli_cuit, 18),
        ('Teléfono', self.cli_tel, 18),
        ('Dirección', self.cli_dir, 32),
        ('Localidad', self.cli_localidad, 18),
        ('Provincia', self.cli_provincia, 18),
    ]
    for idx, (lbl, var, ancho) in enumerate(campos_cli):
        tk.Label(form, text=lbl).grid(row=0, column=idx, sticky='w')
        ent = tk.Entry(form, textvariable=var, width=ancho)
        ent.grid(row=1, column=idx, padx=4, sticky='w')
        if lbl == 'CUIT':
            ent.bind('<FocusOut>', lambda _e: self._cli_cuit_focus_out())

    tk.Label(form, text='Cond. fiscal').grid(row=2, column=0, sticky='w', pady=(6, 0))
    ttk.Combobox(
        form,
        textvariable=self.cli_cond_iva,
        values=CONDICIONES_IVA_FISCALES,
        width=22,
        state='readonly',
    ).grid(row=3, column=0, padx=4, sticky='w')

    tk.Label(form, text='Email').grid(row=2, column=1, sticky='w', pady=(6, 0))
    tk.Entry(form, textvariable=self.cli_email, width=30).grid(row=3, column=1, columnspan=2, padx=4, sticky='we')

    if not hasattr(self, 'cli_fiscal_estado_var'):
        self.cli_fiscal_estado_var = tk.StringVar(value='Estado fiscal: -')
    self.cli_fiscal_estado_lbl = tk.Label(form, textvariable=self.cli_fiscal_estado_var, anchor='w')
    self.cli_fiscal_estado_lbl.grid(row=3, column=3, columnspan=2, sticky='w', padx=(10, 4))

    if not hasattr(self, 'cli_padron_estado_var'):
        self.cli_padron_estado_var = tk.StringVar(value='ARCA: sin consultar')
    self.cli_padron_estado_lbl = tk.Label(form, textvariable=self.cli_padron_estado_var, anchor='w')
    self.cli_padron_estado_lbl.grid(row=4, column=0, columnspan=5, sticky='w', padx=4, pady=(6, 0))
    self.cli_padron_btn = tk.Button(form, text='Consultar ARCA/AFIP', command=lambda: self._cli_consultar_arca_click())
    self.cli_padron_btn.grid(row=4, column=5, sticky='w', padx=4, pady=(6, 0))

    try:
        if not _padron_consulta_habilitada(_afip_cfg_padron(self)):
            self.cli_padron_btn.configure(text='ARCA desactivada')
    except Exception:
        pass

    for var in (self.cli_nombre, self.cli_cuit, self.cli_email, self.cli_cond_iva):
        try:
            var.trace_add('write', self._cli_actualizar_estado_fiscal)
        except Exception:
            pass

    cont = tk.Frame(frame)
    cont.pack(fill='both', expand=True, padx=10, pady=10)

    self.cli_tree = ttk.Treeview(cont, columns=('nombre', 'cuit', 'cond_iva', 'tel', 'dir', 'loc', 'prov'), show='headings')
    for col, txt, w in [
        ('nombre', 'Nombre', 220), ('cuit', 'CUIT', 150), ('cond_iva', 'Cond. fiscal', 170), ('tel', 'Teléfono', 130),
        ('dir', 'Dirección', 320), ('loc', 'Localidad', 150), ('prov', 'Provincia', 140)
    ]:
        self.cli_tree.heading(col, text=txt)
        self.cli_tree.column(col, width=w)

    vsb = ttk.Scrollbar(cont, orient='vertical', command=self.cli_tree.yview)
    self.cli_tree.configure(yscrollcommand=vsb.set)
    self.cli_tree.pack(side='left', fill='both', expand=True)
    vsb.pack(side='right', fill='y')

    self.cli_tree.bind('<<TreeviewSelect>>', self._cli_on_select)
    self._cli_crear_context_menu()
    self._cli_actualizar_estado_fiscal()
    _txt, _col = _padron_estado_reposo(self)
    self._cli_actualizar_estado_padron(_txt, _col)
    self._cli_refrescar_tabla()
