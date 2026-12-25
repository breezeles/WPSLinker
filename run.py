"""源码运行入口：``python run.py``（无需先安装为包）。"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from wps_linker.ui.main_window import main  # noqa: E402  (需先补 sys.path)

if __name__ == "__main__":
    main()
