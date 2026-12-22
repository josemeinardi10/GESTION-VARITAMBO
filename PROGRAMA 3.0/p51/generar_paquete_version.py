# -*- coding: utf-8 -*-
from __future__ import annotations

from gv_core_packaging import create_version_package


def main() -> None:
    res = create_version_package()
    print('Paquete de versión generado.')
    print('ZIP:', res.get('zip_path', ''))
    print('MANIFEST:', res.get('manifest_path', ''))


if __name__ == '__main__':
    main()
