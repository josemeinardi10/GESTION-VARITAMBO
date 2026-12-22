# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os

import gv_core_config as cfg
from gv_core_scalability import exportar_reporte_escalabilidad
from gv_data_backend import DataBackend


def _load_payload(path: str):
    try:
        if os.path.exists(path):
            with open(path, 'r', encoding='utf-8') as fh:
                return json.load(fh)
    except Exception:
        pass
    return None


def main() -> int:
    backend = DataBackend()
    payload = _load_payload(getattr(cfg, 'ARCHIVO_ESCALABILIDAD_OPERATIVA', os.path.join(cfg.BASE_DIR, 'escalabilidad_operativa.json')) )
    result = exportar_reporte_escalabilidad(payload, backend_status=backend.status(), base_dir=cfg.BASE_DIR)
    print('Reporte de escalabilidad exportado correctamente.')
    print('TXT :', result.get('txt_path', ''))
    print('JSON:', result.get('json_path', ''))
    print('ZIP :', result.get('zip_path', ''))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
