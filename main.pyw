"""图形界面入口（配合 pythonw / PyInstaller --windowed 使用，不弹黑色控制台窗口）。

打包成窗口程序后 sys.stdout / sys.stderr 是 None，任何 print 或警告都会抛异常，
所以这里先把它们兜底到日志文件，出问题时也能在日志里看到完整报错。
"""

import os
import sys
import tempfile
from pathlib import Path

if sys.stdout is None or sys.stderr is None:
    try:
        log_dir = Path(os.environ.get("TEMP") or tempfile.gettempdir())
        log_dir.mkdir(parents=True, exist_ok=True)
        _stream = open(log_dir / "Excel合并助手-错误日志.txt", "a", encoding="utf-8", buffering=1)
    except Exception:
        _stream = open(os.devnull, "w", encoding="utf-8")
    if sys.stdout is None:
        sys.stdout = _stream
    if sys.stderr is None:
        sys.stderr = _stream

sys.path.insert(0, str(Path(__file__).resolve().parent))

from excel_merger.ui import run   # noqa: E402

if __name__ == "__main__":
    run()
