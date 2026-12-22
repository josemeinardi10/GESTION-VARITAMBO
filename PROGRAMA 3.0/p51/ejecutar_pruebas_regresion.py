# -*- coding: utf-8 -*-
from __future__ import annotations

from gv_core_regression_tests import export_regression_tests_bundle


def main() -> None:
    bundle = export_regression_tests_bundle(include_live=True)
    print('Pruebas de regresión ejecutadas.')
    print('TXT:', bundle.get('txt_path', ''))
    print('JSON:', bundle.get('json_path', ''))


if __name__ == '__main__':
    main()
