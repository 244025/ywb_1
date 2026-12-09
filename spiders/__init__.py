# -*- coding: utf-8 -*-
"""本项目内的 Logo / 软件截图爬虫（从联想商店、应用宝抓取，保存到 assets/）。"""

import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))
