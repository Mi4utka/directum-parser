# test_simple.py
"""Простой тест работоспособности"""

import sys
from pathlib import Path

# Добавляем текущую директорию в path
sys.path.insert(0, str(Path(__file__).parent))

print("Тест 1: Импорт модулей по отдельности...")

# Тестируем каждый импорт отдельно
try:
    from src.src_config.settings import excel_config, parser_config
    print("✅ settings импортирован")
except ImportError as e:
    print(f"❌ settings: {e}")

try:
    from src.utils.formatters import clean_text, clean_amount
    print("✅ formatters импортирован")
except ImportError as e:
    print(f"❌ formatters: {e}")

try:
    from src.utils.validators import DocumentValidator
    print("✅ validators импортирован")
except ImportError as e:
    print(f"❌ validators: {e}")

try:
    from src.utils.logger import setup_logger
    print("✅ logger импортирован")
except ImportError as e:
    print(f"❌ logger: {e}")

try:
    from src.models.document import DirectumDocument
    print("✅ document импортирован")
except ImportError as e:
    print(f"❌ document: {e}")

try:
    from src.models.regulation import RegulationDeterminer
    print("✅ regulation импортирован")
except ImportError as e:
    print(f"❌ regulation: {e}")

try:
    from src.core.data_processor import DataProcessor
    print("✅ data_processor импортирован")
except ImportError as e:
    print(f"❌ data_processor: {e}")

try:
    from src.core.excel_handler import ExcelHandler
    print("✅ excel_handler импортирован")
except ImportError as e:
    print(f"❌ excel_handler: {e}")

try:
    from src.core.word_parser import WordParser
    print("✅ word_parser импортирован")
except ImportError as e:
    print(f"❌ word_parser: {e}")

print("\n✅ Тест завершен!")