# src/utils/formatters.py
"""Утилиты форматирования"""

import re
from typing import Optional


def clean_text(text: str) -> str:
    """Очищает текст от служебных символов Word"""
    if not text:
        return ""
    
    # Убираем служебные символы
    text = text.replace('\r\x07', '')
    text = text.replace('\x07', '')
    text = text.replace('\r', ' ')
    text = text.replace('\n', ' ')
    text = text.replace('\xa0', ' ')  # неразрывный пробел
    
    # Убираем множественные пробелы
    text = ' '.join(text.split())
    
    return text.strip()


def clean_amount(amount_str: str) -> float:
    """
    Преобразует строку с суммой в число
    Примеры: "1 115 000,00" -> 1115000.0
    """
    if not amount_str or amount_str in ['-', '—', 'н/д']:
        return 0.0
    
    # Убираем все кроме цифр, запятых и точек
    cleaned = re.sub(r'[^\d.,]', '', amount_str)
    
    # Заменяем запятую на точку
    cleaned = cleaned.replace(',', '.')
    
    # Если несколько точек, оставляем последнюю как десятичный разделитель
    parts = cleaned.split('.')
    if len(parts) > 2:
        cleaned = ''.join(parts[:-1]) + '.' + parts[-1]
    
    try:
        return float(cleaned)
    except (ValueError, TypeError):
        return 0.0


def format_phone(phone: str) -> str:
    """Форматирует телефон в единый формат"""
    if not phone:
        return ""
    
    # Оставляем только цифры
    digits = re.sub(r'\D', '', phone)
    
    # Форматируем
    if len(digits) == 11 and digits[0] in '78':
        return f"+7 ({digits[1:4]}) {digits[4:7]}-{digits[7:9]}-{digits[9:11]}"
    elif len(digits) == 10:
        return f"+7 ({digits[0:3]}) {digits[3:6]}-{digits[6:8]}-{digits[8:10]}"
    
    return phone