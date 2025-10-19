# src/core/data_processor.py
"""Модуль обработки и обогащения данных"""

import re
from typing import List, Optional
import logging

from ..models.document import DirectumDocument
from ..models.regulation import RegulationDeterminer
from ..utils.validators import DocumentValidator
from ..utils.formatters import clean_amount

logger = logging.getLogger(__name__)


class DataProcessor:
    """Процессор для обработки документов"""
    
    def __init__(self):
        self.regulation_determiner = RegulationDeterminer()
        self.validator = DocumentValidator()
    
    def process_document(self, document: DirectumDocument) -> DirectumDocument:
        """
        Обрабатывает документ: валидация, обогащение, определение регламента
        
        Args:
            document: Исходный документ
            
        Returns:
            Обработанный документ
        """
        # 1. Очистка и конвертация суммы
        document.amount = clean_amount(document.amount_str)
        
        # 2. Определение регламента
        document.regulation = self.regulation_determiner.determine(
            category=document.category,
            amount=document.amount
        )
        
        # 3. Валидация
        is_valid, errors = document.validate()
        if not is_valid:
            logger.warning(f"Документ имеет ошибки валидации: {errors}")
        
        # 4. Дополнительная обработка (если нужно)
        document = self._enrich_document(document)
        
        return document
    
    def process_batch(self, documents: List[DirectumDocument]) -> List[DirectumDocument]:
        """Обрабатывает пакет документов"""
        processed = []
        
        for doc in documents:
            try:
                processed_doc = self.process_document(doc)
                processed.append(processed_doc)
            except Exception as e:
                logger.error(f"Ошибка обработки документа {doc.file_path}: {e}")
        
        return processed
    
    def _enrich_document(self, document: DirectumDocument) -> DirectumDocument:
        """Дополнительное обогащение документа"""
        
        # Извлечение email из поля заказчика если есть
        email_pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
        if document.zakazchik and not document.email:
            emails = re.findall(email_pattern, document.zakazchik)
            if emails:
                document.email = emails[0]
        
        # Извлечение телефона
        phone_pattern = r'[\+]?[7-8]?[\s-]?KATEX_INLINE_OPEN?[\d]{3}KATEX_INLINE_CLOSE?[\s-]?[\d]{3}[\s-]?[\d]{2}[\s-]?[\d]{2}'
        if document.zakazchik and not document.phones:
            phones = re.findall(phone_pattern, document.zakazchik)
            if phones:
                document.phones = phones[0]
        
        return document