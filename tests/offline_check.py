"""离线能力自检：确认网络被彻底封死，且程序不会加载任何联网库。"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from excel_merger.offline import enforce_offline, is_offline, network_modules_loaded

print("启用前:", is_offline())
print("启用结果:", enforce_offline())
print("启用后:", is_offline())

import excel_merger.engine   # noqa: E402  导入程序本体，确认不会顺带拉起联网库
import excel_merger.ui       # noqa: E402

print("导入 engine/ui 后加载的联网库:", network_modules_loaded() or "无")

import socket                # noqa: E402

cases = (
    ("socket.socket()", lambda: socket.socket()),
    ("create_connection", lambda: socket.create_connection(("example.com", 80), timeout=1)),
    ("getaddrinfo", lambda: socket.getaddrinfo("example.com", 80)),
    ("gethostbyname", lambda: socket.gethostbyname("example.com")),
)
blocked = 0
for label, func in cases:
    try:
        func()
        print(f"  {label:20} 竟然成功了  <-- 有问题")
    except OSError as exc:
        blocked += 1
        print(f"  {label:20} 已拦截: {exc}")

print(f"\n结果：{blocked}/{len(cases)} 个联网入口被拦截",
      "，且没有任何联网库被加载" if not network_modules_loaded() else "，但发现联网库")
sys.exit(0 if blocked == len(cases) and not network_modules_loaded() else 1)
