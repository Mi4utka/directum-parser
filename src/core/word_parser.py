# src/core/word_parser.py
"""Основной модуль парсинга Word документов"""

import win32com.client
from pathlib import Path
from typing import Dict, Optional, List
import logging
from contextlib import contextmanager

from ..models.document import DirectumDocument
from ..src_config.settings import parser_config
from ..utils.formatters import clean_text

logger = logging.getLogger(__name__)


class WordParser:
    """Парсер документов Word с FormFields"""
    
    def __init__(self, verbose: bool = None):
        self.verbose = verbose if verbose is not None else parser_config.verbose
        self.word_app = None
        
    @contextmanager
    def word_application(self):
        """Контекстный менеджер для безопасной работы с Word"""
        try:
            self.word_app = win32com.client.Dispatch("Word.Application")
            self.word_app.Visible = False
            self.word_app.DisplayAlerts = False
            yield self.word_app
        finally:
            if self.word_app:
                try:
                    self.word_app.Quit()
                except:
                    pass
                self.word_app = None
    
    def parse_document(self, file_path: str | Path) -> Optional[DirectumDocument]:
        """
        Парсит документ Word и возвращает объект DirectumDocument
        
        Args:
            file_path: Путь к документу
            
        Returns:
            DirectumDocument или None при ошибке
        """
        file_path = Path(file_path).absolute()
        
        if not file_path.exists():
            logger.error(f"Файл не найден: {file_path}")
            return None
        
        if self.verbose:
            print(f"\n📄 Обработка: {file_path.name}")
        
        with self.word_application() as word:
            try:
                # Открываем документ
                doc = word.Documents.Open(str(file_path))
                
                # Извлекаем данные
                raw_data = self._extract_data(doc)
                
                # Закрываем документ
                doc.Close(False)
                
                if not raw_data:
                    logger.warning(f"Не удалось извлечь данные из {file_path.name}")
                    return None
                
                # Создаем объект документа
                document = DirectumDocument.from_dict(raw_data, file_path)
                
                if self.verbose:
                    print(f"✅ Извлечено полей: {len(raw_data)}")
                
                return document
                
            except Exception as e:
                logger.error(f"Ошибка при парсинге {file_path.name}: {e}")
                return None
    
    def _extract_data(self, doc) -> Dict[str, str]:
        """Извлекает данные из документа Word"""
        if doc.Tables.Count == 0:
            logger.warning("В документе нет таблиц")
            return {}
        
        data = {}
        table = doc.Tables(1)
        rows = table.Rows.Count
        
        for row_idx in range(1, min(rows + 1, parser_config.max_rows_to_parse)):
            try:
                # Получаем текст из ячеек
                key = self._get_cell_text(table.Cell(row_idx, 1))
                value = self._get_cell_text(table.Cell(row_idx, 2))
                
                # Сохраняем если это валидная пара
                if key and value and key != value:
                    data[key] = value
                    
                    if self.verbose and parser_config.save_debug_info:
                        logger.debug(f"  {key}: {value[:50]}...")
                        
            except Exception as e:
                logger.debug(f"Пропуск строки {row_idx}: {e}")
                continue
        
        return data
    
    def _get_cell_text(self, cell) -> str:
        """Извлекает текст из ячейки Word"""
        text = ""
        
        try:
            # Обычный текст
            text = cell.Range.Text
            
            if parser_config.clean_word_symbols:
                text = clean_text(text)
            
            # FormFields
            if cell.Range.FormFields.Count > 0:
                ff_value = cell.Range.FormFields(1).Result
                if ff_value:
                    text = ff_value
            
            # ContentControls
            if cell.Range.ContentControls.Count > 0:
                cc_value = cell.Range.ContentControls(1).Range.Text
                if cc_value:
                    text = cc_value
                    
        except Exception as e:
            logger.debug(f"Ошибка чтения ячейки: {e}")
        
        return text.strip()
    
    def parse_multiple(self, file_paths: List[Path]) -> List[DirectumDocument]:
        """Парсит несколько документов"""
        documents = []
        
        with self.word_application():
            for file_path in file_paths:
                doc = self.parse_document(file_path)
                if doc:
                    documents.append(doc)
        
        return documents