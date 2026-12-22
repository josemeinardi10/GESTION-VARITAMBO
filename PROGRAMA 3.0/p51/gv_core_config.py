# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import sys
from pathlib import Path


def _obtener_carpeta_programa() -> str:
    try:
        if getattr(sys, "frozen", False):
            return str(Path(sys.executable).resolve().parent)
    except Exception:
        pass
    return str(Path(__file__).resolve().parent)


def _obtener_carpeta_datos(carpeta_programa: str) -> str:
    app_dir = Path(carpeta_programa)
    if (app_dir / "PORTABLE.txt").exists():
        return str(app_dir)
    if (app_dir / "clientes.json").exists() or (app_dir / "listas_guardadas.json").exists() or (app_dir / "recibos.json").exists():
        return str(app_dir)
    base = os.environ.get("APPDATA") or os.environ.get("LOCALAPPDATA") or str(Path.home())
    return str(Path(base) / "GestionVaritambo")


APP_DIR = _obtener_carpeta_programa()
BASE_DIR = _obtener_carpeta_datos(APP_DIR)
CARPETA_LOGS = os.path.join(BASE_DIR, "LOGS")
CARPETA_BACKUPS = os.path.join(BASE_DIR, "BACKUPS")

os.makedirs(BASE_DIR, exist_ok=True)
os.makedirs(CARPETA_LOGS, exist_ok=True)
os.makedirs(CARPETA_BACKUPS, exist_ok=True)


def ruta_recurso(nombre_archivo: str) -> str:
    p_data = os.path.join(BASE_DIR, nombre_archivo)
    if os.path.exists(p_data):
        return p_data
    return os.path.join(APP_DIR, nombre_archivo)


CARPETA_FACTURAS = os.path.join(BASE_DIR, "FACTURAS")
CARPETA_FACTURAS_CF = os.path.join(CARPETA_FACTURAS, "CONSUMIDOR FINAL")

ARCHIVO_LISTAS = os.path.join(BASE_DIR, "listas_guardadas.json")
ARCHIVO_PRODUCTOS = os.path.join(BASE_DIR, "productos.json")
ARCHIVO_STOCK_MOVIMIENTOS = os.path.join(BASE_DIR, "stock_movimientos.json")
ARCHIVO_CLIENTES = os.path.join(BASE_DIR, "clientes.json")
ARCHIVO_RESUMENES = os.path.join(BASE_DIR, "resumenes_cuenta.json")
ARCHIVO_RECIBOS = os.path.join(BASE_DIR, "recibos.json")
ARCHIVO_REMITOS = os.path.join(BASE_DIR, "remitos.json")
ARCHIVO_ORDENES_SERVICIO = os.path.join(BASE_DIR, "ordenes_servicio.json")
ARCHIVO_FACTURAS = os.path.join(BASE_DIR, "facturas.json")
ARCHIVO_COTIZACION_BNA = os.path.join(BASE_DIR, "cotizacion_bna.json")
CARPETA_RESUMENES = os.path.join(BASE_DIR, "RESUMENES DE CUENTA")
CARPETA_RECIBOS = os.path.join(BASE_DIR, "RECIBOS")
CARPETA_REMITOS = os.path.join(BASE_DIR, "REMITOS")
CARPETA_ORDENES_SERVICIO = os.path.join(BASE_DIR, "ORDENES DE SERVICIO")
CARPETA_DB_CLIENTES = os.path.join(BASE_DIR, "CLIENTES")
ARCHIVO_DB_CLIENTES = os.path.join(CARPETA_DB_CLIENTES, "CLIENTES.xlsx")
CARPETA_DB_CHEQUES = os.path.join(BASE_DIR, "CHEQUES")
ARCHIVO_DB_CHEQUES = os.path.join(CARPETA_DB_CHEQUES, "CHEQUES.xlsx")
ARCHIVO_DB_CHEQUES_PROPIOS = os.path.join(CARPETA_DB_CHEQUES, "CHEQUES_PROPIOS.xlsx")
ARCHIVO_CAJA = os.path.join(BASE_DIR, "caja.json")
CARPETA_CAJA = os.path.join(BASE_DIR, "CAJA")
ARCHIVO_DB_CAJA = os.path.join(CARPETA_CAJA, "CAJA.xlsx")
ARCHIVO_COMPRAS = os.path.join(BASE_DIR, "compras.json")
CARPETA_COMPRAS = os.path.join(BASE_DIR, "COMPRAS")
ARCHIVO_DB_COMPRAS = os.path.join(CARPETA_COMPRAS, "COMPRAS.xlsx")
ARCHIVO_CAJA_XLSX = os.path.join(CARPETA_CAJA, "CAJA.xlsx")
ARCHIVO_AFIP_CFG = os.path.join(BASE_DIR, "afip_config.json")
ARCHIVO_PROVEEDORES = os.path.join(BASE_DIR, "proveedores.json")
ARCHIVO_USUARIOS = os.path.join(BASE_DIR, "usuarios.json")
ARCHIVO_ROLES = os.path.join(BASE_DIR, "roles.json")
ARCHIVO_AUDITORIA_USUARIOS = os.path.join(BASE_DIR, "auditoria_usuarios.json")
ARCHIVO_SEGURIDAD_OPERATIVA = os.path.join(BASE_DIR, "seguridad_operativa.json")
ARCHIVO_ESCALABILIDAD_OPERATIVA = os.path.join(BASE_DIR, "escalabilidad_operativa.json")
ARCHIVO_ARCHIVOS_GENERADOS = os.path.join(BASE_DIR, "archivos_generados.json")
ARCHIVO_SINCRONIZACION_OPERATIVA = os.path.join(BASE_DIR, "sincronizacion_operativa.json")
ARCHIVO_USUARIO_SESION = os.path.join(BASE_DIR, "usuario_sesion.json")
CARPETA_DB_PROVEEDORES = os.path.join(BASE_DIR, "PROVEEDORES")
ARCHIVO_DB_PROVEEDORES = os.path.join(CARPETA_DB_PROVEEDORES, "PROOVEDORES.xlsx")
CARPETA_PROVEEDORES_DOCS = os.path.join(CARPETA_DB_PROVEEDORES, "DOCUMENTOS")

EMPRESA_NOMBRE = "VARITAMBO"
EMPRESA_LINEAS = [
    "Titular: José M. Meinardi",
    "CUIT: 20-40572762-6",
    "Dirección: Mitre 143, Las Varillas; Córdoba",
    "Tel: 351-8107237 / 353-5668395",
    "Email: varitambojosemeinardi@gmail.com",
]
EMPRESA_CUIT = "20-40572762-6"
EMPRESA_CUIT_NUM = "20405727626"
EMPRESA_INGRESOS_BRUTOS = "286728260"
EMPRESA_INICIO_ACTIVIDADES = "01/03/2022"
LOGO_ARCHIVO = "logo_varitambo.png"

AFIP_UNIDADES_MEDIDA = [
    ("00", "SIN DESCRIPCION"),
    ("01", "KILOGRAMO"),
    ("02", "METROS"),
    ("03", "METRO CUADRADO"),
    ("04", "METRO CUBICO"),
    ("05", "LITROS"),
    ("06", "1000 KILOWATT HORA"),
    ("07", "UNIDAD"),
    ("08", "PAR"),
    ("09", "DOCENA"),
    ("10", "QUILATE"),
    ("11", "MILLAR"),
    ("14", "GRAMO"),
    ("15", "MILIMETRO"),
    ("16", "MMCUBICO"),
    ("17", "KILOMETRO"),
    ("18", "HECTOLITRO"),
    ("20", "CENTIMETRO"),
    ("25", "JGO.PQT.MAZO NAIPES"),
    ("27", "CMCUBICO"),
    ("29", "TONELADA"),
    ("30", "DAMCUBICO"),
    ("31", "HMCUBICO"),
    ("32", "KMCUBICO"),
    ("33", "MICROGRAMO"),
    ("34", "NANOGRAMO"),
    ("35", "PICOGRAMO"),
    ("41", "MILIGRAMO"),
    ("47", "MILILITRO"),
    ("48", "CURIE"),
    ("49", "MILICURIE"),
    ("50", "MICROCURIE"),
    ("51", "UIACTHOR"),
    ("52", "MUIACTHOR"),
    ("53", "KGBASE"),
    ("54", "GRUESA"),
    ("61", "KG.BRUTO"),
    ("62", "UIACTANT"),
    ("63", "MUIACTANT"),
    ("64", "UIACTIG"),
    ("65", "MUIACTIG"),
    ("66", "KGACTIVO"),
    ("67", "GRACTIVO"),
    ("68", "GRAMO BASE"),
]
AFIP_UNIDADES_MEDIDA_VALUES = [d for c, d in AFIP_UNIDADES_MEDIDA]
AFIP_UNIDADES_MEDIDA_BY_CODE = dict(AFIP_UNIDADES_MEDIDA)
AFIP_UNIDADES_MEDIDA_BY_DESC = {str(d).strip().upper(): str(c) for c, d in AFIP_UNIDADES_MEDIDA}


def afip_um_parse(label: str) -> tuple[str, str]:
    s = (label or "").strip()
    if not s:
        return ("00", "SIN DESCRIPCION")
    m = re.match(r"^(\d{2})\s*[- ]\s*(.+)$", s)
    if m:
        cod = m.group(1)
        desc = (m.group(2).strip() or AFIP_UNIDADES_MEDIDA_BY_CODE.get(cod, "SIN DESCRIPCION"))
        return (cod, desc)
    if re.match(r"^\d{2}$", s):
        cod = s
        return (cod, AFIP_UNIDADES_MEDIDA_BY_CODE.get(cod, "SIN DESCRIPCION"))
    key = s.strip().upper()
    cod = AFIP_UNIDADES_MEDIDA_BY_DESC.get(key)
    if cod:
        return (cod, AFIP_UNIDADES_MEDIDA_BY_CODE.get(cod, key))
    return ("00", "SIN DESCRIPCION")


AFIP_CONDICIONES_VENTA_VALUES = [
    'Contado',
    'Tarjeta de Débito',
    'Tarjeta de Crédito',
    'Cuenta Corriente',
    'Cheque',
    'Tiquet',
    'Otros Medios de Pago Electrónicos',
    'Otra',
]

AFIP_TIPOS_COMPROBANTE = [
    ("Factura A", 1),
    ("Nota de Débito A", 2),
    ("Nota de Crédito A", 3),
    ("Recibo A", 4),
    ("Factura B", 6),
    ("Nota de Débito B", 7),
    ("Nota de Crédito B", 8),
    ("Recibo B", 9),
    ("Factura C", 11),
    ("Nota de Débito C", 12),
    ("Nota de Crédito C", 13),
    ("Recibo C", 15),
    ("Factura de Exportación", 19),
    ("Nota de Débito E", 20),
    ("Nota de Crédito E", 21),
    ("Factura M", 51),
    ("Nota de Débito M", 52),
    ("Nota de Crédito M", 53),
    ("Recibo M", 54),
]
AFIP_TIPO_CBTE_BY_DESC = {str(d): int(c) for d, c in AFIP_TIPOS_COMPROBANTE}
AFIP_TIPO_CBTE_BY_CODE = {int(c): str(d) for d, c in AFIP_TIPOS_COMPROBANTE}
AFIP_TIPOS_COMPROBANTE_RI_VALUES = [
    "Factura A", "Nota de Débito A", "Nota de Crédito A", "Recibo A",
    "Factura B", "Nota de Débito B", "Nota de Crédito B", "Recibo B",
    "Factura C", "Nota de Débito C", "Nota de Crédito C", "Recibo C",
    "Factura M", "Nota de Débito M", "Nota de Crédito M", "Recibo M",
]


def afip_cbte_tipo_num(tipo_desc: str) -> int:
    if not tipo_desc:
        return 0
    n = int(AFIP_TIPO_CBTE_BY_DESC.get(str(tipo_desc), 0) or 0)
    if n:
        return n
    t = str(tipo_desc)
    letra = "A" if " A" in t else ("B" if " B" in t else ("M" if " M" in t else "C"))
    return {"A": 1, "B": 6, "C": 11, "M": 51}.get(letra, 11)
