# src/utils/validators.py
"""Валидаторы данных"""

import re
from typing import List, Tuple


class DocumentValidator:
    """Валидатор документов"""
    
    @staticmethod
    def validate_email(email: str) -> bool:
        """Проверяет корректность email"""
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return bool(re.match(pattern, email))
    
    @staticmethod
    def validate_inn(inn: str) -> bool:
        """Проверяет корректность ИНН"""
        if not inn or not inn.isdigit():
            return False
        
        if len(inn) not in [10, 12]:
            return False
        
        # Можно добавить проверку контрольной суммы
        return True
    
    @staticmethod
    def validate_phone(phone: str) -> bool:
        """Проверяет корректность телефона"""
        # Убираем все кроме цифр
        digits = re.sub(r'\D', '', phone)
        
        # Российский номер должен быть 10 или 11 цифр
        return len(digits) in [10, 11]
    
    @staticmethod
    def validate_amount(amount: float) -> bool:
        """Проверяет корректность суммы"""
        return amount > 0