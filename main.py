# main_simple.py
"""Упрощенная версия для тестирования"""

import win32com.client
from pathlib import Path
import openpyxl
from datetime import datetime


def parse_directum_simple(file_path):
    """Простая версия парсера"""
    
    print(f"\n{'='*70}")
    print(f"📄 Обработка файла: {Path(file_path).name}")
    print(f"{'='*70}")
    
    data = {}
    word = None
    
    try:
        # Открываем Word
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        # Открываем документ
        doc = word.Documents.Open(str(Path(file_path).absolute()))
        
        if doc.Tables.Count == 0:
            print("❌ В документе нет таблиц!")
            return data
        
        table = doc.Tables(1)
        rows = table.Rows.Count
        
        print(f"📊 Найдена таблица: {rows} строк\n")
        
        # Читаем данные
        for row_idx in range(1, min(rows + 1, 100)):
            try:
                # Получаем текст из ячеек
                cell_1 = table.Cell(row_idx, 1)
                cell_2 = table.Cell(row_idx, 2)
                
                text_1 = cell_1.Range.Text
                text_2 = cell_2.Range.Text
                
                # Чистим текст
                text_1 = text_1.replace('\r\x07', '').replace('\x07', '').strip()
                text_2 = text_2.replace('\r\x07', '').replace('\x07', '').strip()
                
                # Проверяем FormFields
                if cell_2.Range.FormFields.Count > 0:
                    ff_value = cell_2.Range.FormFields(1).Result
                    if ff_value:
                        text_2 = ff_value
                
                # Сохраняем пару
                if text_1 and text_2 and text_1 != text_2:
                    data[text_1] = text_2
                    print(f"  {text_1}: {text_2[:50]}...")
                    
            except Exception as e:
                continue
        
        doc.Close(False)
        
    except Exception as e:
        print(f"❌ Ошибка: {e}")
        
    finally:
        if word:
            try:
                word.Quit()
            except:
                pass
    
    print(f"\n✅ Извлечено полей: {len(data)}")
    return data


def save_to_excel_simple(data, excel_path='реестр_закупок.xlsx'):
    """Простое сохранение в Excel"""
    
    if not data:
        print("❌ Нет данных для сохранения!")
        return
    
    print(f"\n💾 Сохранение в Excel: {excel_path}")
    
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
    except:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([
            'Месяц', 'Ссылка Директум', 'Заказчик', 'Инициатор',
            'Контрагент', 'Наша организация', 'Категория',
            'Предмет договора', 'Сумма договора, руб.',
            'Регламент', 'Статус размещения'
        ])
    
    # Добавляем строку
    ws.append([
        datetime.now().strftime('%Y-%m'),
        '',
        data.get('Заказчик', ''),
        data.get('Инициатор', ''),
        data.get('Контрагент', ''),
        data.get('Наша организация', ''),
        data.get('Категория', ''),
        data.get('Предмет договора', ''),
        data.get('Сумма договора, руб.', ''),
        'Стандартный',
        'Новая'
    ])
    
    wb.save(excel_path)
    print(f"✅ Данные сохранены в Excel!")


def main():
    """Главная функция"""
    print("""
    ╔═══════════════════════════════════════════════════════════════════╗
    ║         УПРОЩЕННЫЙ ПАРСЕР ДИРЕКТУМ (для тестирования)             ║
    ╚═══════════════════════════════════════════════════════════════════╝
    """)
    
    import sys
    
    if len(sys.argv) > 1:
        file_path = sys.argv[1]
    else:
        file_path = input("\nВведите путь к файлу (или Enter для 'сводка по договору.docx'): ").strip()
        if not file_path:
            file_path = "сводка по договору.docx"
    
    if Path(file_path).exists():
        data = parse_directum_simple(file_path)
        if data:
            save_to_excel_simple(data)
        else:
            print("\n😢 Данные не найдены")
    else:
        print(f"❌ Файл не найден: {file_path}")


if __name__ == "__main__":
    main()