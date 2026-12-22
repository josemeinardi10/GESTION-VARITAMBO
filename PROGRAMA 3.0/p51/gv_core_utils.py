# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import re
import subprocess
from datetime import date, datetime

import tkinter as tk


def _hex_a_rgb(color: str, default=(44, 123, 229)):
    try:
        color = (color or "").strip()
        if re.fullmatch(r"#[0-9a-fA-F]{6}", color):
            return tuple(int(color[i:i+2], 16) for i in (1, 3, 5))
        if re.fullmatch(r"#[0-9a-fA-F]{3}", color):
            return tuple(int(color[i] * 2, 16) for i in (1, 2, 3))
    except Exception:
        pass
    return default

def _rgb_a_hex(rgb) -> str:
    try:
        r, g, b = [max(0, min(255, int(v))) for v in rgb]
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return "#2c7be5"

def _mezclar_color(color1: str, color2: str, ratio: float = 0.5) -> str:
    ratio = max(0.0, min(1.0, float(ratio)))
    r1, g1, b1 = _hex_a_rgb(color1)
    r2, g2, b2 = _hex_a_rgb(color2)
    rgb = (
        round(r1 * (1.0 - ratio) + r2 * ratio),
        round(g1 * (1.0 - ratio) + g2 * ratio),
        round(b1 * (1.0 - ratio) + b2 * ratio),
    )
    return _rgb_a_hex(rgb)

def win_short_path(p: str) -> str:
    """Convierte una ruta Windows a 8.3 (sin espacios) para evitar problemas con OpenSSL/WSAA."""
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(4096)
        r = ctypes.windll.kernel32.GetShortPathNameW(str(p), buf, 4096)
        return buf.value if r else p
    except Exception:
        return p

def ensure_openssl_env():
    """Asegura que el OpenSSL instalado sea el que usa PyAfipWs (PATH + OPENSSL_CONF)."""
    try:
        import shutil
        openssl = shutil.which('openssl')
        if not openssl:
            cand = r"C:\\Program Files\\OpenSSL-Win64\\bin\\openssl.exe"
            if os.path.exists(cand):
                openssl = cand
        if openssl:
            bdir = os.path.dirname(openssl)
            os.environ['PATH'] = bdir + os.pathsep + os.environ.get('PATH','')
            for name in ('openssl.cnf','openssl.cfg'):
                for pp in (
                    os.path.join(bdir, name),
                    os.path.join(os.path.dirname(bdir), 'ssl', name),
                    os.path.join(os.path.dirname(bdir), 'bin', name),
                ):
                    if os.path.exists(pp):
                        os.environ.setdefault('OPENSSL_CONF', pp)
                        return
    except Exception:
        return

def solo_digitos(s: str) -> str:
    return "".join(ch for ch in (s or "") if ch.isdigit())


CONDICIONES_IVA_FISCALES = [
    "Responsable Inscripto",
    "Monotributo",
    "Exento",
    "Consumidor Final",
    "IVA No Alcanzado",
    "Cliente del Exterior",
]


def cuit_formatear(s: str) -> str:
    digs = solo_digitos(s)
    if len(digs) == 11:
        return f"{digs[:2]}-{digs[2:10]}-{digs[10:]}"
    return str(s or "").strip()


def cuit_validar(s: str) -> tuple[bool, str]:
    digs = solo_digitos(s)
    if len(digs) != 11:
        return False, "El CUIT debe tener 11 dígitos."
    pesos = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]
    try:
        total = sum(int(digs[i]) * pesos[i] for i in range(10))
        resto = total % 11
        verif = 11 - resto
        if verif == 11:
            verif = 0
        elif verif == 10:
            verif = 9
        ok = verif == int(digs[-1])
    except Exception:
        ok = False
    if ok:
        return True, "CUIT válido."
    return False, "El CUIT no es válido (falló el dígito verificador)."


def email_es_valido(email: str) -> bool:
    txt = str(email or "").strip()
    if not txt:
        return True
    return bool(re.fullmatch(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+", txt))


def cond_iva_normalizar(cond: str) -> str:
    txt = str(cond or "").strip()
    if not txt:
        return ""
    mapa = {
        "ri": "Responsable Inscripto",
        "responsable inscripto": "Responsable Inscripto",
        "monotributista": "Monotributo",
        "monotributo": "Monotributo",
        "exento": "Exento",
        "consumidor final": "Consumidor Final",
        "cf": "Consumidor Final",
        "iva no alcanzado": "IVA No Alcanzado",
        "no alcanzado": "IVA No Alcanzado",
        "cliente del exterior": "Cliente del Exterior",
        "exterior": "Cliente del Exterior",
    }
    return mapa.get(txt.lower(), txt)


def validar_datos_fiscales_basicos(*, nombre: str, cuit: str, cond_iva: str, email: str = "", require_cuit: bool = True) -> dict:
    errores: list[str] = []
    advertencias: list[str] = []
    nombre_txt = str(nombre or "").strip()
    cuit_fmt = cuit_formatear(cuit)
    cond_norm = cond_iva_normalizar(cond_iva)
    if not nombre_txt:
        errores.append("Falta el nombre o razón social.")
    ok_cuit = False
    msg_cuit = ''
    cuit_norm = solo_digitos(cuit_fmt)
    if cuit_norm:
        ok_cuit, msg_cuit = cuit_validar(cuit_fmt)
        if not ok_cuit:
            errores.append(msg_cuit)
    elif require_cuit:
        errores.append("Ingresá un CUIT válido.")
    if cond_norm not in CONDICIONES_IVA_FISCALES:
        errores.append("Seleccioná una condición fiscal válida.")
    if email and not email_es_valido(email):
        errores.append("El email no tiene un formato válido.")
    if cond_norm == "Consumidor Final":
        advertencias.append("Consumidor Final solo conviene para ventas de mostrador o clientes no inscriptos.")
    texto = "OK" if not errores else "Revisar"
    if errores:
        texto = " | ".join(errores)
    elif advertencias:
        texto = " | ".join(advertencias)
    return {
        "ok": not errores,
        "errores": errores,
        "advertencias": advertencias,
        "nombre": nombre_txt,
        "cuit": cuit_fmt,
        "cuit_norm": cuit_norm,
        "cuit_es_valido": ok_cuit,
        "cond_iva": cond_norm,
        "email": str(email or "").strip(),
        "texto": texto,
    }


def validar_datos_cliente_abm(*, nombre: str, cuit: str, cond_iva: str, email: str = "") -> dict:
    errores: list[str] = []
    advertencias: list[str] = []
    nombre_txt = str(nombre or "").strip()
    cuit_txt = str(cuit or "").strip()
    cuit_norm = solo_digitos(cuit_txt)
    cuit_fmt = cuit_formatear(cuit_txt)
    cond_norm = cond_iva_normalizar(cond_iva)

    if not nombre_txt:
        errores.append("Falta el nombre o razón social.")
    if not cuit_norm:
        advertencias.append("CUIT vacío: el cliente se puede guardar igual.")
    else:
        ok_cuit, _msg_cuit = cuit_validar(cuit_fmt)
        if not ok_cuit:
            advertencias.append("Advertencia: el identificador cargado no valida como CUIT, pero el cliente se puede guardar igual.")
        else:
            ok_cuit = True
    if cond_norm not in CONDICIONES_IVA_FISCALES:
        errores.append("Seleccioná una condición fiscal válida.")
    if email and not email_es_valido(email):
        errores.append("El email no tiene un formato válido.")
    if cond_norm == "Consumidor Final":
        advertencias.append("Consumidor Final solo conviene para ventas de mostrador o clientes no inscriptos.")

    texto = "OK" if not errores else "Revisar"
    if errores:
        texto = " | ".join(errores)
    elif advertencias:
        texto = " | ".join(advertencias)

    return {
        "ok": not errores,
        "errores": errores,
        "advertencias": advertencias,
        "nombre": nombre_txt,
        "cuit": cuit_fmt,
        "cuit_norm": cuit_norm,
        "cuit_es_valido": len(cuit_norm) == 11 and cuit_validar(cuit_fmt)[0],
        "cond_iva": cond_norm,
        "email": str(email or "").strip(),
        "texto": texto,
    }

def safe_float(s) -> float:
    """Convierte a float de forma tolerante.
    Acepta str con coma/punto, y también números (int/float).
    """
    if s is None:
        return 0.0
    if isinstance(s, (int, float)):
        try:
            return float(s)
        except Exception:
            return 0.0
    try:
        s = str(s).strip()
    except Exception:
        return 0.0

    if not s:
        return 0.0
    s = s.replace("$", "").replace(" ", "")
    # dejar solo dígitos y separadores (incluye signo)
    s = re.sub(r"[^0-9,\.\-]", "", s)

    while s.endswith(".") or s.endswith(","):
        s = s[:-1]

    if not s:
        return 0.0

    if "," in s and "." in s:
        # 1.234,56 -> 1234.56
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." not in s:
        s = s.replace(",", ".")
    else:
        # varios puntos -> miles
        if s.count(".") > 1:
            s = s.replace(".", "")

    while s.endswith(".") or s.endswith(","):
        s = s[:-1]

    if not s:
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0

def askstring_modal(title: str, prompt: str, parent=None, initialvalue: str | None = "", width: int = 46):
    """
    Reemplazo de askstring_modal que SIEMPRE queda arriba y en modo modal
    hasta que el usuario confirme/cancele.

    - Acepta parent (Tk o Toplevel) para mantener la ventana sobre el programa.
    - Devuelve None si se cancela, o el texto ingresado (puede ser vacío).
    """
    # Determinar ventana padre real
    try:
        base = parent.winfo_toplevel() if parent is not None else (tk._default_root or None)
    except Exception:
        base = tk._default_root or None

    if base is None:
        # último recurso: crear root si no existe (no debería pasar en este programa)
        base = tk.Tk()
        base.withdraw()

    dlg = tk.Toplevel(base)
    dlg.title(str(title or ""))
    dlg.transient(base)
    dlg.grab_set()
    dlg.resizable(False, False)
    try:
        dlg.attributes("-topmost", True)
    except Exception:
        pass

    frm = tk.Frame(dlg, padx=12, pady=10)
    frm.pack(fill="both", expand=True)

    lbl = tk.Label(frm, text=str(prompt or ""), justify="left", anchor="w", wraplength=520)
    lbl.pack(fill="x")

    var = tk.StringVar(value="" if initialvalue is None else str(initialvalue))
    ent = tk.Entry(frm, textvariable=var, width=width)
    ent.pack(fill="x", pady=(8, 10))

    result = {"value": None}

    def _ok():
        result["value"] = var.get()
        dlg.destroy()

    def _cancel():
        result["value"] = None
        dlg.destroy()

    btns = tk.Frame(frm)
    btns.pack(fill="x")
    tk.Button(btns, text="Cancelar", width=10, command=_cancel).pack(side="right")
    tk.Button(btns, text="Aceptar", width=10, command=_ok).pack(side="right", padx=(6, 0))

    dlg.bind("<Return>", lambda e: _ok())
    dlg.bind("<Escape>", lambda e: _cancel())

    # Centrar sobre la ventana base
    dlg.update_idletasks()
    try:
        bx = base.winfo_rootx()
        by = base.winfo_rooty()
        bw = base.winfo_width()
        bh = base.winfo_height()
        w = dlg.winfo_width()
        h = dlg.winfo_height()
        x = bx + max(0, (bw - w) // 2)
        y = by + max(0, (bh - h) // 2)
        dlg.geometry(f"+{x}+{y}")
    except Exception:
        pass

    ent.focus_force()
    try:
        ent.selection_range(0, "end")
    except Exception:
        pass

    dlg.wait_window()
    return result["value"]

def parse_fecha_ddmmyyyy(s: str):
    s = (s or "").strip()
    if not s:
        return None
    try:
        return datetime.strptime(s, "%d/%m/%Y")
    except Exception:
        return None

def fmt_money_es(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def fmt_money_input(valor) -> str:
    try:
        return fmt_money_es(safe_float(valor))
    except Exception:
        return "0,00"

def set_money_var(var) -> None:
    try:
        txt = var.get()
    except Exception:
        return
    if str(txt or "").strip() == "":
        return
    try:
        var.set(fmt_money_input(txt))
    except Exception:
        pass

def es_forma_cheque(forma: str) -> bool:
    return (forma or "").strip().upper() in ("CHEQUE", "ECHEQ")

def sanitize_name(s: str, max_len: int = 60) -> str:
    s = (s or "").strip()
    s = re.sub(r'[<>:"/\\|?*]', "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s[:max_len] if len(s) > max_len else s

def hoy_str() -> str:
    return datetime.now().strftime("%d/%m/%Y")

def hoy_ymd() -> str:
    return datetime.now().strftime("%Y%m%d")


def resolver_ruta_archivo_generado(ruta: str, source=None, kind: str = "pdf", search: bool = True) -> str:
    try:
        from gv_core_shared_files import resolve_existing_generated_path
        return resolve_existing_generated_path(source, ruta, kind=kind, search=search) or (ruta or "")
    except Exception:
        return ruta or ""


def existe_archivo_generado(ruta: str, source=None, kind: str = "pdf", search: bool = False) -> bool:
    try:
        resolved = resolver_ruta_archivo_generado(ruta, source=source, kind=kind, search=search)
        return bool(resolved) and os.path.isfile(resolved)
    except Exception:
        return False

def abrir_pdf(ruta_pdf: str):
    ruta_pdf = resolver_ruta_archivo_generado(ruta_pdf, kind="pdf", search=True)
    try:
        os.startfile(ruta_pdf)  # type: ignore[attr-defined]
    except Exception:
        try:
            import subprocess
            subprocess.Popen(["xdg-open", ruta_pdf])
        except Exception:
            pass

def imprimir_pdf(ruta_pdf: str):
    """Intenta imprimir el PDF en la impresora predeterminada (Windows)."""
    ruta_pdf = resolver_ruta_archivo_generado(ruta_pdf, kind="pdf", search=True)
    try:
        os.startfile(ruta_pdf, "print")  # type: ignore[attr-defined]
        return True
    except Exception:
        return False

def load_json(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default

def save_json(path: str, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

MESES_ES = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]

def carpeta_mes_anio_desde_fecha_str(fecha_ddmmyyyy: str) -> str:
    d = parse_fecha_ddmmyyyy(fecha_ddmmyyyy) or date.today()
    return f"{d.month:02d}-{MESES_ES[d.month-1]} {d.year}"
def abrir_archivo(ruta: str):
    return abrir_pdf(ruta)
