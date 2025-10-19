# src/core/excel_handler.py
"""Модуль для работы с Excel"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pathlib import Path
from typing import List, Optional
import logging

from ..models.document import DirectumDocument
from ..src_config.settings import excel_config, OUTPUT_DIR

logger = logging.getLogger(__name__)


class ExcelHandler:
    """Обработчик Excel файлов"""
    
    def __init__(self, file_path: Optional[str] = None):
        if file_path:
            self.file_path = Path(file_path)
        else:
            self.file_path = OUTPUT_DIR / excel_config.default_filename
        
        self.workbook = None
        self.worksheet = None
        self._init_workbook()
    
    def _init_workbook(self):
        """Инициализирует или создает workbook"""
        if self.file_path.exists():
            self.workbook = openpyxl.load_workbook(self.file_path)
            self.worksheet = self.workbook.active
            logger.info(f"Открыт существующий файл: {self.file_path}")
        else:
            self._create_new_workbook()
    
    def _create_new_workbook(self):
        """Создает новый Excel файл с форматированием"""
        self.workbook = openpyxl.Workbook()
        self.worksheet = self.workbook.active
        self.worksheet.title = excel_config.sheet_name
        
        # Добавляем заголовки
        self.worksheet.append(excel_config.headers)
        
        # Форматируем заголовки
        self._format_headers()
        
        # Устанавливаем ширину колонок
        for col, width in excel_config.column_widths.items():
            self.worksheet.column_dimensions[col].width = width
        
        logger.info(f"Создан новый файл: {self.file_path}")
    
    def _format_headers(self):
        """Форматирует строку заголовков"""
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        header_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for cell in self.worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = header_border
        
        self.worksheet.row_dimensions[1].height = 35
    
    def add_document(self, document: DirectumDocument) -> bool:
        """
        Добавляет документ в Excel
        
        Args:
            document: Объект документа
            
        Returns:
            True если успешно добавлен
        """
        try:
            # Добавляем строку
            row_data = document.to_excel_row()
            self.worksheet.append(row_data)
            row_num = self.worksheet.max_row
            
            # Форматируем строку
            self._format_data_row(row_num)
            
            logger.info(f"Добавлен документ в строку {row_num}")
            return True
            
        except Exception as e:
            logger.error(f"Ошибка добавления документа: {e}")
            return False
    
    def add_documents(self, documents: List[DirectumDocument]) -> int:
        """
        Добавляет несколько документов
        
        Args:
            documents: Список документов
            
        Returns:
            Количество успешно добавленных
        """
        added = 0
        for doc in documents:
            if self.add_document(doc):
                added += 1
        
        return added
    
    def _format_data_row(self, row_num: int):
        """Форматирует строку данных"""
        # Высота строки
        self.worksheet.row_dimensions[row_num].height = 30
        
        # Границы для всех ячеек
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Перенос текста для длинных полей
        wrap_columns = [3, 5, 8]  # Заказчик, Контрагент, Предмет
        
        for col_idx in range(1, 12):  # 11 колонок
            cell = self.worksheet.cell(row=row_num, column=col_idx)
            cell.border = thin_border
            
            if col_idx in wrap_columns:
                cell.alignment = Alignment(wrap_text=True, vertical='top')
            else:
                cell.alignment = Alignment(vertical='center')
    
    def save(self) -> bool:
        """Сохраняет файл"""
        try:
            self.workbook.save(self.file_path)
            logger.info(f"Файл сохранен: {self.file_path}")
            return True
        except Exception as e:
            logger.error(f"Ошибка сохранения: {e}")
            return False
    
    def close(self):
        """Закрывает workbook"""
        if self.workbook:
            self.workbook.close()