# src/utils/logger.py
"""Настройка логирования"""

import logging
import logging.handlers
from pathlib import Path
from datetime import datetime

from ..src_config.settings import LOGS_DIR


def setup_logger(
    name: str = "directum_parser",
    level: int = logging.INFO,
    log_to_file: bool = True,
    log_to_console: bool = True
) -> logging.Logger:
    """
    Настраивает логгер
    
    Args:
        name: Имя логгера
        level: Уровень логирования
        log_to_file: Логировать в файл
        log_to_console: Логировать в консоль
        
    Returns:
        Настроенный логгер
    """
    logger = logging.getLogger(name)
    logger.setLevel(level)
    
    # Формат логов
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    # Обработчик для файла
    if log_to_file:
        log_file = LOGS_DIR / f"{name}_{datetime.now().strftime('%Y%m%d')}.log"
        file_handler = logging.handlers.RotatingFileHandler(
            log_file,
            maxBytes=10 * 1024 * 1024,  # 10 MB
            backupCount=5,
            encoding='utf-8'
        )
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
    
    # Обработчик для консоли
    if log_to_console:
        console_handler = logging.StreamHandler()
        console_handler.setFormatter(formatter)
        logger.addHandler(console_handler)
    
    return logger


# Создаем основной логгер
main_logger = setup_logger()