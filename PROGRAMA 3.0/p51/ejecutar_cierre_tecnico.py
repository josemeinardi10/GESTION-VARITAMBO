# -*- coding: utf-8 -*-
from __future__ import annotations

from gv_core_release_closure import export_technical_closure_bundle


def main() -> int:
    bundle = export_technical_closure_bundle(app=None, include_live=False)
    print('PRO_10 Paso 10F - cierre técnico')
    print('ZIP :', bundle.get('zip_path', ''))
    print('TXT :', bundle.get('txt_path', ''))
    print('JSON:', bundle.get('json_path', ''))
    data = bundle.get('data') or {}
    print('OK  :', 'SI' if data.get('ok') else 'NO')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
