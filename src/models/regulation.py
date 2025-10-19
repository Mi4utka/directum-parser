# src/models/regulation.py
"""Модуль для работы с регламентами"""

from typing import Optional
import logging
from pathlib import Path
import json

from ..src_config.settings import regulation_config, DATA_DIR

logger = logging.getLogger(__name__)


class RegulationDeterminer:
    """Определитель регламентов"""
    
    def __init__(self, rules_file: Optional[Path] = None):
        self.rules_file = rules_file or DATA_DIR / "regulation_rules.json"
        self.rules = self._load_rules()
    
    def _load_rules(self) -> dict:
        """Загружает правила из файла или использует дефолтные"""
        if self.rules_file.exists():
            try:
                with open(self.rules_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                logger.error(f"Ошибка загрузки правил: {e}")
        
        # Дефолтные правила
        return {
            "amount_thresholds": regulation_config.thresholds,
            "category_rules": {
                "Приобретение кормов": {
                    "amount_threshold": 1_000_000,
                    "regulation": "Тендер"
                },
                "Услуги": {
                    "amount_threshold": 200_000,
                    "regulation": "Упрощенный"
                }
            }
        }
    
    def determine(self, category: str, amount: float) -> str:
        """
        Определяет регламент на основе категории и суммы
        
        Args:
            category: Категория закупки
            amount: Сумма договора
            
        Returns:
            Название регламента
        """
        # Сначала проверяем специальные правила по категориям
        category_lower = category.lower()
        
        for cat_pattern, rule in self.rules.get("category_rules", {}).items():
            if cat_pattern.lower() in category_lower:
                if amount >= rule.get("amount_threshold", 0):
                    return rule.get("regulation", "Стандартный")
        
        # Затем применяем общие правила по сумме
        thresholds = self.rules.get("amount_thresholds", regulation_config.thresholds)
        
        if amount < thresholds.get("Упрощенный", 100_000):
            return "Упрощенный"
        elif amount < thresholds.get("Стандартный", 500_000):
            return "Стандартный"
        elif amount < thresholds.get("Расширенный", 3_000_000):
            return "Расширенный"
        else:
            return "Тендер"
    
    def save_rules(self):
        """Сохраняет текущие правила в файл"""
        try:
            with open(self.rules_file, 'w', encoding='utf-8') as f:
                json.dump(self.rules, f, ensure_ascii=False, indent=2)
            logger.info(f"Правила сохранены в {self.rules_file}")
        except Exception as e:
            logger.error(f"Ошибка сохранения правил: {e}")