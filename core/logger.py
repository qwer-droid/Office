"""统一日志配置。

本模块负责给整个项目提供「一次配置、处处可用」的日志对象。

用法::

    from core.logger import get_logger
    logger = get_logger()
    logger.info("批量重命名完成，成功 3 个")

日志去向:
    - 控制台（实时查看，带级别和消息）
    - logs/YYYYMMDD.log（按天分文件，UTF-8 编码，单文件 5MB 轮转）

设计要点:
    重复调用 get_logger() 返回同一个 logger 实例，靠 `if logger.handlers`
    判定，避免多个模块各自调用时同一条日志被写两遍。
"""

import logging
import os
from datetime import datetime
from logging.handlers import RotatingFileHandler

# 日志目录固定在项目根目录下的 logs/，不受运行时工作目录影响
_LOG_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "logs")

# 单个日志文件最大 5MB，最多保留 3 个备份（app.log.1 / app.log.2 / app.log.3）
_MAX_BYTES = 5 * 1024 * 1024
_BACKUP_COUNT = 3


def get_logger(name="OfficeAutoTool"):
    """获取配置好的 logger。

    重复调用返回同一个实例，不会重复挂 handler。

    Args:
        name: logger 名称，默认 OfficeAutoTool。项目内统一用默认值即可。

    Returns:
        已挂好「控制台 handler」和「文件 handler」的 Logger 对象。
    """
    os.makedirs(_LOG_DIR, exist_ok=True)
    log_file = os.path.join(_LOG_DIR, f"{datetime.now().strftime('%Y%m%d')}.log")

    logger = logging.getLogger(name)
    logger.setLevel(logging.INFO)

    # 已经配置过就直接返回，防止重复挂 handler 导致一条日志打两遍
    if logger.handlers:
        return logger

    formatter = logging.Formatter(
        "%(asctime)s - %(levelname)s - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)

    # 用 RotatingFileHandler 而不是 FileHandler：
    # 按天分文件已经避免了跨天膨胀，但单日大批量处理仍可能写到几百 MB，
    # 加一个单片上限更稳。
    file_handler = RotatingFileHandler(
        log_file,
        maxBytes=_MAX_BYTES,
        backupCount=_BACKUP_COUNT,
        encoding="utf-8",
    )
    file_handler.setFormatter(formatter)

    logger.addHandler(console_handler)
    logger.addHandler(file_handler)
    return logger
