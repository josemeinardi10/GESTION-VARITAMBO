# -*- coding: utf-8 -*-
from __future__ import annotations

import json
from gv_core_recovery import create_version_rollback_point

if __name__ == '__main__':
    data = create_version_rollback_point()
    print(json.dumps(data, ensure_ascii=False, indent=2))
