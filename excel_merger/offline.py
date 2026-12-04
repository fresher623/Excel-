"""离线保证：启动时彻底关闭网络能力。

程序本身不含任何联网代码（只用 openpyxl + 标准库）。这里再把 socket 层封住，
这样即使以后误引入了某个会联网的库，也只会得到明确的报错，而不是把数据悄悄发到网上。

需要临时放开时，设环境变量：set EXCEL_MERGER_ALLOW_NETWORK=1
"""

from __future__ import annotations

import os
import socket

BLOCK_MESSAGE = "本程序为离线版，不发起任何网络请求"
_enforced = False


def _blocked(*_args, **_kwargs):
    raise OSError(BLOCK_MESSAGE)


def enforce_offline() -> bool:
    """封掉网络。返回是否真的处于离线模式。"""
    global _enforced
    if _enforced:
        return True
    if os.environ.get("EXCEL_MERGER_ALLOW_NETWORK") == "1":
        return False

    class _BlockedSocket(socket.socket):  # type: ignore[misc, valid-type]
        def __init__(self, *_args, **_kwargs):
            raise OSError(BLOCK_MESSAGE)

    socket.socket = _BlockedSocket          # type: ignore[assignment]
    socket.SocketType = _BlockedSocket      # type: ignore[assignment]
    socket.create_connection = _blocked     # type: ignore[assignment]
    socket.getaddrinfo = _blocked           # type: ignore[assignment]
    socket.gethostbyname = _blocked         # type: ignore[assignment]
    socket.gethostbyname_ex = _blocked      # type: ignore[assignment]
    _enforced = True
    return True


def is_offline() -> bool:
    return _enforced


def network_modules_loaded() -> list[str]:
    """当前进程里已经加载的联网类第三方库（正常运行时应为空）。"""
    import sys

    suspects = ("requests", "urllib3", "httpx", "aiohttp", "websocket", "boto3", "urllib.request")
    return sorted(name for name in suspects if name in sys.modules)
