"""图形界面入口（带控制台，方便看报错）。用法：python main.py"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from excel_merger.ui import run

if __name__ == "__main__":
    run()
