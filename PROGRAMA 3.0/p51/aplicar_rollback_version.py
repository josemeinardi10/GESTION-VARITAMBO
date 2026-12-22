# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import sys
from gv_core_recovery import apply_version_rollback

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('Uso: python aplicar_rollback_version.py <zip_o_carpeta_backup>')
        raise SystemExit(1)
    data = apply_version_rollback(sys.argv[1])
    print(json.dumps(data, ensure_ascii=False, indent=2))
