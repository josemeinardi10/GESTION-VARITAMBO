# -*- coding: utf-8 -*-
from __future__ import annotations

from gv_core_error_hardening import export_error_hardening_bundle


def main() -> int:
    bundle = export_error_hardening_bundle(app=None, include_backend=False)
    print('PRO_10 Paso 10E - endurecimiento de errores')
    print('TXT :', bundle.get('txt_path', ''))
    print('JSON:', bundle.get('json_path', ''))
    data = bundle.get('data') or {}
    print('OK  :', 'SI' if data.get('ok') else 'NO')
    issues = data.get('issues') or []
    if issues:
        print('Observaciones:')
        for item in issues:
            print('-', item)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
