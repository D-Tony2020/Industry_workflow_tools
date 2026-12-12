"""日志与全局异常兜底（v1.3.0 起）。

- 日志写到 <程序目录>/logs/app.log（滚动 1MB × 5）；程序目录不可写时退到 %LOCALAPPDATA%/订单转换工具/logs。
- 打包后是无控制台窗口模式，未捕获异常默认会被静默吞掉；install_excepthook 把它们写进日志。
- GUI 侧另外通过 Tk.report_callback_exception 弹中文提示（见 main.py）。
"""
import logging
import os
import sys
import tempfile
from logging.handlers import RotatingFileHandler

from config import APP_DIR

LOGGER_NAME = "order_tool"
_log_dir = None


def _writable(path):
    try:
        os.makedirs(path, exist_ok=True)
        fd, probe = tempfile.mkstemp(dir=path)
        os.close(fd)
        os.remove(probe)
        return True
    except OSError:
        return False


def get_log_dir():
    """返回实际使用的日志目录（首次调用时确定）"""
    global _log_dir
    if _log_dir:
        return _log_dir
    candidates = [os.path.join(APP_DIR, "logs")]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        candidates.append(os.path.join(local, "订单转换工具", "logs"))
    candidates.append(os.path.join(tempfile.gettempdir(), "order_tool_logs"))
    for c in candidates:
        if _writable(c):
            _log_dir = c
            return c
    _log_dir = tempfile.gettempdir()
    return _log_dir


def setup_logging(level=logging.INFO):
    """幂等：多次调用只挂一次 handler。返回 logger。"""
    logger = logging.getLogger(LOGGER_NAME)
    if logger.handlers:
        return logger
    logger.setLevel(level)
    try:
        handler = RotatingFileHandler(
            os.path.join(get_log_dir(), "app.log"),
            maxBytes=1_000_000, backupCount=5, encoding="utf-8",
        )
        handler.setFormatter(logging.Formatter(
            "%(asctime)s %(levelname)s [%(module)s] %(message)s"))
        logger.addHandler(handler)
    except OSError:
        logger.addHandler(logging.NullHandler())
    return logger


def get_logger():
    return setup_logging()


def install_excepthook():
    """未捕获异常写日志（不改变原有退出行为）"""
    prev = sys.excepthook

    def _hook(exc_type, exc, tb):
        get_logger().critical("未捕获异常", exc_info=(exc_type, exc, tb))
        if prev:
            try:
                prev(exc_type, exc, tb)
            except Exception:  # noqa: BLE001 — windowed 模式下 stderr 可能为 None
                pass

    sys.excepthook = _hook
