# src/config/settings.py
"""Конфигурация парсера"""

from pathlib import Path
from dataclasses import dataclass
from typing import Dict, List

# Базовые пути
BASE_DIR = Path(__file__).parent.parent.parent
DATA_DIR = BASE_DIR / "data"
LOGS_DIR = BASE_DIR / "logs"
OUTPUT_DIR = BASE_DIR / "output"

# Создаем директории если не существуют
for dir_path in [DATA_DIR, LOGS_DIR, OUTPUT_DIR]:
    dir_path.mkdir(exist_ok=True, parents=True)

@dataclass
class ExcelConfig:
    """Настройки Excel"""
    default_filename: str = "реестр_закупок.xlsx"
    sheet_name: str = "Реестр закупок"
    headers: List[str] = None
    column_widths: Dict[str, int] = None
    
    def __post_init__(self):
        if self.headers is None:
            self.headers = [
                'Месяц',
                'Ссылка Директум',
                'Заказчик',
                'Инициатор',
                'Контрагент',
                'Наша организация',
                'Категория',
                'Предмет договора',
                'Сумма договора, руб.',
                'Регламент',
                'Статус размещения'
            ]
        
        if self.column_widths is None:
            self.column_widths = {
                'A': 10, 'B': 25, 'C': 35, 'D': 20, 'E': 30,
                'F': 25, 'G': 20, 'H': 40, 'I': 18, 'J': 15, 'K': 15
            }

@dataclass
class RegulationConfig:
    """Настройки регламентов"""
    thresholds: Dict[str, float] = None
    
    def __post_init__(self):
        if self.thresholds is None:
            self.thresholds = {
                "Упрощенный": 100_000,
                "Стандартный": 500_000,
                "Расширенный": 3_000_000,
                "Тендер": float('inf')
            }

@dataclass
class ParserConfig:
    """Общие настройки парсера"""
    max_rows_to_parse: int = 100
    verbose: bool = True
    save_debug_info: bool = False
    clean_word_symbols: bool = True

# Экземпляры конфигураций
excel_config = ExcelConfig()
regulation_config = RegulationConfig()
parser_config = ParserConfig()