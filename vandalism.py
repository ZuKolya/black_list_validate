import pandas as pd
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Border, Side
import os
import sys

def read_text_file(file_path, encoding='utf-8'):
    """
    Чтение текстового файла с указанной кодировкой
    """
    try:
        with open(file_path, 'r', encoding=encoding) as file:
            return file.read()
    except FileNotFoundError:
        print(f"Ошибка: Файл не найден: {file_path}")
        sys.exit(1)
    except Exception as e:
        print(f"Ошибка при чтении файла: {e}")
        sys.exit(1)

def find_matches_and_export_to_sheet():
    """
    Основная функция - поиск точных комбинаций символов из файла
    """
    # Пути к файлам
    excel_file_path = r"C:\Users\zubovnikolay\Desktop\Проверка.xlsx"
    text_file_path = r"C:\Users\zubovnikolay\Desktop\Words.txt"
    
    # Проверка существования файлов
    if not os.path.exists(excel_file_path):
        print(f"Ошибка: Excel файл не найден: {excel_file_path}")
        return
    if not os.path.exists(text_file_path):
        print(f"Ошибка: Текстовый файл не найден: {text_file_path}")
        return
    
    # Чтение слов из текстового файла (сохраняем пробелы и все символы!)
    print("Чтение комбинаций из текстового файла...")
    text_content = read_text_file(text_file_path, 'utf-8')
    # Сохраняем все как есть, включая пробелы в начале/конце
    combinations = [line for line in text_content.split('\n') if line.strip()]
    print(f"Найдено {len(combinations)} комбинаций для поиска")
    
    # Покажем первые 10 комбинаций для проверки
    print("Примеры комбинаций:")
    for i, combo in enumerate(combinations[:10]):
        print(f"  {i+1}. '{combo}' (длина: {len(combo)})")
    
    # Открытие Excel файла
    print("Открытие Excel файла...")
    try:
        wb = load_workbook(excel_file_path)
    except Exception as e:
        print(f"Ошибка при открытии Excel файла: {e}")
        return
    
    # Получение первого листа
    ws = wb.worksheets[0]
    
    # Удаление старого листа "Совпадения" если существует
    print("Подготовка листа для результатов...")
    if "Совпадения" in wb.sheetnames:
        del wb["Совпадения"]
    
    # Создание нового листа
    ws_matches = wb.create_sheet("Совпадения", len(wb.sheetnames))
    
    # Словарь для хранения результатов
    found_matches = {}
    
    # Получаем все ячейки с текстовыми данными
    print("Сбор всех ячеек для поиска...")
    all_cells = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                # Преобразуем все в строку для поиска
                cell_value = str(cell.value)
                all_cells.append((cell.row, cell.column, cell_value))
    
    total_cells = len(all_cells)
    print(f"Всего ячеек для обработки: {total_cells}")
    
    # Поиск совпадений для каждой комбинации
    print("Поиск совпадений...")
    
    for combo_index, combo in enumerate(combinations, 1):
        if combo_index % 10 == 0:
            print(f"Обработано {combo_index}/{len(combinations)} комбинаций...")
        
        matches_for_combo = set()
        
        for cell_row, cell_col, cell_value in all_cells:
            # Регистронезависимый поиск точной комбинации символов
            if combo.lower() in cell_value.lower():
                matches_for_combo.add(cell_value)
        
        if matches_for_combo:
            found_matches[combo] = matches_for_combo
    
    # Запись результатов на лист
    print("Запись результатов...")
    result_row = 1
    
    # Заголовки
    ws_matches.cell(row=result_row, column=1, value="Комбинация для поиска")
    ws_matches.cell(row=result_row, column=2, value="Найденные значения")
    result_row += 1
    
    for combo, matches in found_matches.items():
        # Столбец A - искомая комбинация
        ws_matches.cell(row=result_row, column=1, value=combo)
        
        # Столбцы B, C, D... - найденные значения
        for i, match_value in enumerate(matches, start=2):
            ws_matches.cell(row=result_row, column=i, value=match_value)
        
        result_row += 1
    
    # Форматирование листа
    print("Форматирование листа...")
    last_row = ws_matches.max_row
    
    if last_row > 1:  # Если есть данные кроме заголовка
        # 1. Жирный шрифт для первого столбца и заголовков
        bold_font = Font(bold=True)
        for row in range(1, last_row + 1):
            ws_matches.cell(row=row, column=1).font = bold_font
        
        # Заголовки жирным
        for col in range(1, 3):
            ws_matches.cell(row=1, column=col).font = bold_font
        
        # 2. Границы для всех ячеек с данными
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in range(1, last_row + 1):
            for col in range(1, ws_matches.max_column + 1):
                if ws_matches.cell(row=row, column=col).value:
                    ws_matches.cell(row=row, column=col).border = thin_border
        
        # 3. Высота всех строк = 14.4
        for row in range(1, last_row + 1):
            ws_matches.row_dimensions[row].height = 14.4
        
        # 4. Перенос текста для всех ячеек
        for row in ws_matches.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=ws_matches.max_column):
            for cell in row:
                cell.alignment = openpyxl.styles.Alignment(wrap_text=True)
        
        # 5. Автоподбор ширины столбцов
        for col in range(1, ws_matches.max_column + 1):
            ws_matches.column_dimensions[openpyxl.utils.get_column_letter(col)].auto_size = True
    
    # Сохранение файла
    print("Сохранение файла...")
    try:
        wb.save(excel_file_path)
        print(f"Готово! Результаты сохранены в листе 'Совпадения' файла: {excel_file_path}")
        print(f"Найдено совпадений для {len(found_matches)} комбинаций из {len(combinations)}")
        
        # Статистика
        if found_matches:
            print("\nПримеры найденных совпадений:")
            for i, (combo, matches) in enumerate(list(found_matches.items())[:5]):
                print(f"  '{combo}' → найдено {len(matches)} совпадений")
        
    except Exception as e:
        print(f"Ошибка при сохранении файла: {e}")

if __name__ == "__main__":
    print("Запуск поиска точных комбинаций символов...")
    find_matches_and_export_to_sheet()