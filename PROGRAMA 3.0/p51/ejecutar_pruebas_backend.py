# -*- coding: utf-8 -*-
from __future__ import annotations

import sys

from gv_core_backend_tests import export_backend_automatic_tests_bundle


def main() -> int:
    bundle = export_backend_automatic_tests_bundle(include_live=True)
    data = bundle.get('data') or {}
    print('Pruebas automáticas backend ejecutadas.')
    print(f"TXT : {bundle.get('txt_path', '')}")
    print(f"JSON: {bundle.get('json_path', '')}")
    summary = data.get('summary') or {}
    print(
        'Resumen: '
        f"total={summary.get('total', 0)} | ok={summary.get('passed', 0)} | "
        f"advertencias={summary.get('warnings', 0)} | errores={summary.get('failed', 0)}"
    )
    return 0 if data.get('ok') else 1


if __name__ == '__main__':
    raise SystemExit(main())
