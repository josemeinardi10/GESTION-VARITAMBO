# -*- coding: utf-8 -*-
from __future__ import annotations

import json
from gv_core_recovery import create_integral_backup

if __name__ == '__main__':
    data = create_integral_backup()
    print(json.dumps(data, ensure_ascii=False, indent=2))
