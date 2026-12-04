"""无人值守驱动界面并截图，用来检查四个页签的实际渲染效果。"""

from __future__ import annotations

import ctypes
import sys
import time
import traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

try:                                    # 让截图坐标和窗口坐标一致（高分屏必需）
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    pass

from PIL import ImageGrab

from excel_merger import ui

SHOT_DIR = ROOT / ".build"
SHOT_DIR.mkdir(exist_ok=True)


def pump(app, seconds: float = 0.35) -> None:
    end = time.time() + seconds
    while time.time() < end:
        app.update()
        time.sleep(0.02)


def shot(app, name: str, margin: tuple[int, int, int, int] = (-8, -40, 8, 4)) -> None:
    try:
        app.state("normal")
        app.deiconify()
    except Exception:
        pass
    app.lift()
    app.attributes("-topmost", True)
    pump(app, 0.6)
    x, y = app.winfo_rootx(), app.winfo_rooty()
    w, h = app.winfo_width(), app.winfo_height()
    box = (x + margin[0], y + margin[1], x + w + margin[2], y + h + margin[3])
    ImageGrab.grab(bbox=box).save(SHOT_DIR / name)
    print("shot:", name, box)


def main() -> int:
    # 这两个对话框会卡住脚本，替换成固定返回
    ui.filedialog.askdirectory = lambda **kw: str(ROOT / "output")
    ui.messagebox.askyesno = lambda *a, **kw: False
    ui.messagebox.showinfo = lambda *a, **kw: None
    ui.messagebox.showerror = lambda *a, **kw: print("[showerror]", a)

    app = ui.MergeApp()
    app.geometry("1280x900+40+40")
    app.lift()
    app.attributes("-topmost", True)
    app.focus_force()
    pump(app, 0.8)

    try:
        files = sorted(str(p) for p in (ROOT / "samples").glob("*"))
        app.add_paths(files)
        pump(app, 0.6)
        shot(app, "ui_1_files.png")

        app.notebook.select(app.tab_template)
        shot(app, "ui_2_template.png")

        app.start_preview()
        for _ in range(300):
            pump(app, 0.05)
            if app.worker is None or not app.worker.is_alive():
                break
        pump(app, 0.8)
        print("预览行数:", len(app.preview_rows), "状态:", app.status_label.cget("text"))
        shot(app, "ui_3_preview.png")

        app.start_export()
        for _ in range(300):
            pump(app, 0.05)
            if app.worker is None or not app.worker.is_alive():
                break
        pump(app, 0.8)
        print("导出:", app.last_output, "状态:", app.status_label.cget("text"))
        app.notebook.select(app.tab_log)
        shot(app, "ui_4_log.png")
        return 0
    except Exception:
        traceback.print_exc()
        shot(app, "ui_error.png")
        return 1
    finally:
        try:
            app._on_close()
        except Exception:
            pass


if __name__ == "__main__":
    sys.exit(main())
