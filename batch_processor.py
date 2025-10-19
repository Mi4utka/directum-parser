# batch_processor.py
"""Модуль для пакетной обработки документов с расширенными возможностями"""

import sys
from pathlib import Path
from datetime import datetime
from typing import List, Optional, Dict, Any
import json
import csv

from src.core.word_parser import WordParser
from src.core.excel_handler import ExcelHandler
from src.core.data_processor import DataProcessor
from src.models.document import DirectumDocument
from src.utils.logger import setup_logger
from src.src_config.settings import OUTPUT_DIR, LOGS_DIR

logger = setup_logger("batch_processor")


class BatchProcessor:
    """Класс для пакетной обработки документов"""
    
    def __init__(
        self,
        output_excel: Optional[str] = None,
        save_json: bool = False,
        save_csv: bool = False,
        skip_errors: bool = True
    ):
        """
        Args:
            output_excel: Путь к выходному Excel файлу
            save_json: Сохранять ли результаты в JSON
            save_csv: Сохранять ли результаты в CSV
            skip_errors: Пропускать ли файлы с ошибками
        """
        self.output_excel = output_excel
        self.save_json = save_json
        self.save_csv = save_csv
        self.skip_errors = skip_errors
        
        self.parser = WordParser(verbose=False)
        self.processor = DataProcessor()
        self.excel_handler = ExcelHandler(output_excel) if output_excel else None
        
        self.results = []
        self.errors = []
        self.statistics = {
            'total_files': 0,
            'processed': 0,
            'errors': 0,
            'start_time': datetime.now(),
            'end_time': None,
            'total_amount': 0.0
        }
    
    def process_files(self, file_paths: List[Path]) -> Dict[str, Any]:
        """
        Обрабатывает список файлов
        
        Args:
            file_paths: Список путей к файлам
            
        Returns:
            Словарь с результатами и статистикой
        """
        self.statistics['total_files'] = len(file_paths)
        logger.info(f"Начало обработки {len(file_paths)} файлов")
        
        for idx, file_path in enumerate(file_paths, 1):
            logger.info(f"[{idx}/{len(file_paths)}] Обработка: {file_path.name}")
            
            try:
                # Парсим документ
                document = self.parser.parse_document(file_path)
                
                if document:
                    # Обрабатываем
                    document = self.processor.process_document(document)
                    document.directum_link = f"Файл: {file_path.name}"
                    
                    # Сохраняем результат
                    self.results.append(document)
                    self.statistics['processed'] += 1
                    self.statistics['total_amount'] += document.amount
                    
                    # Добавляем в Excel если нужно
                    if self.excel_handler:
                        self.excel_handler.add_document(document)
                else:
                    self._handle_error(file_path, "Не удалось распарсить документ")
                    
            except Exception as e:
                self._handle_error(file_path, str(e))
                if not self.skip_errors:
                    raise
        
        # Завершаем обработку
        self._finalize()
        
        return {
            'results': self.results,
            'errors': self.errors,
            'statistics': self.statistics
        }
    
    def process_folder(self, folder_path: Path) -> Dict[str, Any]:
        """
        Обрабатывает все Word файлы в папке
        
        Args:
            folder_path: Путь к папке
            
        Returns:
            Словарь с результатами
        """
        folder_path = Path(folder_path)
        
        if not folder_path.exists():
            raise ValueError(f"Папка не найдена: {folder_path}")
        
        # Находим все Word файлы
        word_files = list(folder_path.glob("*.docx"))
        word_files.extend(folder_path.glob("*.doc"))
        word_files = [f for f in word_files if not f.name.startswith('~$')]
        
        if not word_files:
            logger.warning(f"Не найдено Word файлов в папке {folder_path}")
            return {'results': [], 'errors': [], 'statistics': self.statistics}
        
        return self.process_files(word_files)
    
    def process_folders(self, folder_paths: List[Path]) -> Dict[str, Any]:
        """Обрабатывает несколько папок"""
        all_files = []
        
        for folder_path in folder_paths:
            folder_path = Path(folder_path)
            if folder_path.exists():
                word_files = list(folder_path.glob("*.docx"))
                word_files.extend(folder_path.glob("*.doc"))
                word_files = [f for f in word_files if not f.name.startswith('~$')]
                all_files.extend(word_files)
        
        return self.process_files(all_files)
    
    def _handle_error(self, file_path: Path, error_message: str):
        """Обрабатывает ошибку"""
        self.errors.append({
            'file': str(file_path),
            'error': error_message,
            'timestamp': datetime.now().isoformat()
        })
        self.statistics['errors'] += 1
        logger.error(f"Ошибка в файле {file_path.name}: {error_message}")
    
    def _finalize(self):
        """Завершает обработку и сохраняет результаты"""
        self.statistics['end_time'] = datetime.now()
        duration = self.statistics['end_time'] - self.statistics['start_time']
        self.statistics['duration_seconds'] = duration.total_seconds()
        
        # Сохраняем Excel
        if self.excel_handler:
            self.excel_handler.save()
            self.excel_handler.close()
            logger.info(f"Excel сохранен: {self.excel_handler.file_path}")
        
        # Сохраняем JSON если нужно
        if self.save_json:
            self._save_json()
        
        # Сохраняем CSV если нужно
        if self.save_csv:
            self._save_csv()
        
        # Сохраняем отчет об ошибках
        if self.errors:
            self._save_errors_report()
        
        # Выводим статистику
        self._print_statistics()
    
    def _save_json(self):
        """Сохраняет результаты в JSON"""
        json_file = OUTPUT_DIR / f"results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        
        data = {
            'statistics': {
                **self.statistics,
                'start_time': self.statistics['start_time'].isoformat(),
                'end_time': self.statistics['end_time'].isoformat() if self.statistics['end_time'] else None
            },
            'documents': [
                {
                    'file': str(doc.file_path) if doc.file_path else None,
                    'zakazchik': doc.zakazchik,
                    'kontragent': doc.kontragent,
                    'category': doc.category,
                    'amount': doc.amount,
                    'regulation': doc.regulation,
                    'parse_date': doc.parse_date.isoformat()
                }
                for doc in self.results
            ],
            'errors': self.errors
        }
        
        with open(json_file, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        
        logger.info(f"JSON сохранен: {json_file}")
    
    def _save_csv(self):
        """Сохраняет результаты в CSV"""
        csv_file = OUTPUT_DIR / f"results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        
        with open(csv_file, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f, delimiter=';')
            
            # Заголовки
            writer.writerow([
                'Файл', 'Заказчик', 'Контрагент', 'Категория',
                'Сумма', 'Регламент', 'Дата обработки'
            ])
            
            # Данные
            for doc in self.results:
                writer.writerow([
                    str(doc.file_path) if doc.file_path else '',
                    doc.zakazchik,
                    doc.kontragent,
                    doc.category,
                    doc.amount,
                    doc.regulation,
                    doc.parse_date.strftime('%Y-%m-%d %H:%M:%S')
                ])
        
        logger.info(f"CSV сохранен: {csv_file}")
    
    def _save_errors_report(self):
        """Сохраняет отчет об ошибках"""
        error_file = LOGS_DIR / f"errors_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        
        with open(error_file, 'w', encoding='utf-8') as f:
            json.dump(self.errors, f, ensure_ascii=False, indent=2)
        
        logger.warning(f"Отчет об ошибках: {error_file}")
    
    def _print_statistics(self):
        """Выводит статистику обработки"""
        print("\n" + "="*60)
        print("📊 СТАТИСТИКА ОБРАБОТКИ")
        print("="*60)
        print(f"Всего файлов:        {self.statistics['total_files']}")
        print(f"Успешно обработано:  {self.statistics['processed']}")
        print(f"Ошибок:              {self.statistics['errors']}")
        print(f"Общая сумма:         {self.statistics['total_amount']:,.2f} руб.")
        
        if self.statistics['end_time']:
            duration = self.statistics['duration_seconds']
            print(f"Время обработки:     {duration:.1f} сек.")
            
            if self.statistics['processed'] > 0:
                avg_time = duration / self.statistics['processed']
                print(f"Среднее время/файл:  {avg_time:.2f} сек.")
        
        print("="*60)


def main():
    """Главная функция для запуска пакетной обработки"""
    import argparse
    
    parser = argparse.ArgumentParser(
        description="Пакетная обработка документов Директум"
    )
    
    parser.add_argument('folders', nargs='+', help='Папки для обработки')
    parser.add_argument('-o', '--output', help='Выходной Excel файл')
    parser.add_argument('--json', action='store_true', help='Сохранить в JSON')
    parser.add_argument('--csv', action='store_true', help='Сохранить в CSV')
    parser.add_argument('--stop-on-error', action='store_true', 
                       help='Остановиться при первой ошибке')
    
    args = parser.parse_args()
    
    print("""
    ╔═══════════════════════════════════════════════════════════════════╗
    ║              ПАКЕТНЫЙ ПРОЦЕССОР ДОКУМЕНТОВ                        ║
    ╚═══════════════════════════════════════════════════════════════════╝
    """)
    
    # Создаем процессор
    processor = BatchProcessor(
        output_excel=args.output or str(OUTPUT_DIR / f"batch_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"),
        save_json=args.json,
        save_csv=args.csv,
        skip_errors=not args.stop_on_error
    )
    
    # Обрабатываем папки
    folder_paths = [Path(f) for f in args.folders]
    results = processor.process_folders(folder_paths)
    
    # Выводим результат
    if results['errors']:
        print(f"\n⚠️ Обработка завершена с {len(results['errors'])} ошибками")
        print("Первые 5 ошибок:")
        for error in results['errors'][:5]:
            print(f"  - {Path(error['file']).name}: {error['error']}")
    else:
        print("\n✅ Обработка завершена успешно!")


if __name__ == "__main__":
    main()