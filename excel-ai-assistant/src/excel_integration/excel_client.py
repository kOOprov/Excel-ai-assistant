"""
Клиент для работы с Excel через xlwings с fallback на COM API.

Предоставляет единый интерфейс для работы с Excel независимо от backend.
"""

import sys
import os
import re
from typing import Optional, Dict, List, Any, Tuple
from enum import Enum

# Импорт настроек
try:
    # Попытка абсолютного импорта (если config в sys.path)
    from config.settings import (
        EXCEL_CONNECTION_TIMEOUT,
        EXCEL_OPERATION_TIMEOUT,
        EXCEL_RETRY_COUNT,
        MAX_RANGE_SIZE,
        MAX_COLUMNS,
        MAX_ROWS,
        VALIDATE_RANGE_ADDRESSES,
        ALLOW_LARGE_RANGES,
        LOG_EXCEL_OPERATIONS,
        EXCEL_BACKEND_PRIORITY,
        AUTO_DETECT_HEADERS,
        AUTO_DETECT_DATA_TYPES,
        MIN_HEADER_ROW,
        MAX_HEADER_ROW,
        USED_RANGE_PADDING,
    )
except ImportError:
    try:
        # Попытка относительного импорта (из корня проекта)
        project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        if project_root not in sys.path:
            sys.path.insert(0, project_root)
        from config.settings import (
            EXCEL_CONNECTION_TIMEOUT,
            EXCEL_OPERATION_TIMEOUT,
            EXCEL_RETRY_COUNT,
            MAX_RANGE_SIZE,
            MAX_COLUMNS,
            MAX_ROWS,
            VALIDATE_RANGE_ADDRESSES,
            ALLOW_LARGE_RANGES,
            LOG_EXCEL_OPERATIONS,
            EXCEL_BACKEND_PRIORITY,
            AUTO_DETECT_HEADERS,
            AUTO_DETECT_DATA_TYPES,
            MIN_HEADER_ROW,
            MAX_HEADER_ROW,
            USED_RANGE_PADDING,
        )
    except ImportError:
        # Значения по умолчанию, если config недоступен
        EXCEL_CONNECTION_TIMEOUT = 5.0
        EXCEL_OPERATION_TIMEOUT = 10.0
        EXCEL_RETRY_COUNT = 3
        MAX_RANGE_SIZE = 10000
        MAX_COLUMNS = 1000
        MAX_ROWS = 100000
        VALIDATE_RANGE_ADDRESSES = True
        ALLOW_LARGE_RANGES = False
        LOG_EXCEL_OPERATIONS = True
        EXCEL_BACKEND_PRIORITY = ["xlwings", "com"]
        AUTO_DETECT_HEADERS = True
        AUTO_DETECT_DATA_TYPES = True
        MIN_HEADER_ROW = 1
        MAX_HEADER_ROW = 5
        USED_RANGE_PADDING = 5


class ExcelBackend(Enum):
    """Типы backend для работы с Excel."""
    XLWINGS = "xlwings"
    COM = "com"
    NONE = "none"


class ExcelClientError(Exception):
    """Базовое исключение для ошибок ExcelClient."""
    pass


class ExcelConnectionError(ExcelClientError):
    """Ошибка подключения к Excel."""
    pass


class ExcelOperationError(ExcelClientError):
    """Ошибка выполнения операции с Excel."""
    pass


class ExcelRangeError(ExcelClientError):
    """Ошибка работы с диапазоном."""
    pass


class ExcelClient:
    """
    Клиент для работы с Excel через xlwings с fallback на COM API.
    
    Предоставляет единый интерфейс для работы с Excel независимо от backend.
    Автоматически выбирает доступный backend (xlwings → COM).
    """
    
    def __init__(self):
        """
        Инициализирует ExcelClient.
        
        Не выполняет подключение к Excel - для этого нужно вызвать connect().
        """
        self._backend: ExcelBackend = ExcelBackend.NONE
        self._xlwings_app = None
        self._com_app = None
        self._workbook = None
        self._worksheet = None
        self._connected = False
        
        # Попытка импорта backend библиотек
        self._xlwings_available = False
        self._com_available = False
        
        try:
            import xlwings as xw
            self._xlwings_available = True
        except ImportError:
            pass
        
        if sys.platform == 'win32':
            try:
                import win32com.client
                self._com_available = True
            except ImportError:
                pass
    
    def connect(self) -> bool:
        """
        Подключается к активному приложению Excel.
        
        Пытается использовать backend в порядке приоритета:
        1. xlwings (если доступен)
        2. COM API (если доступен и на Windows)
        
        Returns:
            True если подключение успешно, False иначе
            
        Raises:
            ExcelConnectionError: Если подключение не удалось
        """
        if self._connected:
            return True
        
        for backend_name in EXCEL_BACKEND_PRIORITY:
            try:
                if backend_name == "xlwings" and self._xlwings_available:
                    if self._connect_xlwings():
                        self._backend = ExcelBackend.XLWINGS
                        self._connected = True
                        if LOG_EXCEL_OPERATIONS:
                            print(f"[ExcelClient] Подключено через xlwings")
                        return True
                
                elif backend_name == "com" and self._com_available:
                    if self._connect_com():
                        self._backend = ExcelBackend.COM
                        self._connected = True
                        if LOG_EXCEL_OPERATIONS:
                            print(f"[ExcelClient] Подключено через COM API")
                        return True
            
            except Exception as e:
                if LOG_EXCEL_OPERATIONS:
                    print(f"[ExcelClient] Ошибка подключения через {backend_name}: {e}")
                continue
        
        raise ExcelConnectionError(
            "Не удалось подключиться к Excel. "
            "Убедитесь, что Excel запущен и доступен xlwings или pywin32."
        )
    
    def _connect_xlwings(self) -> bool:
        """Подключается через xlwings."""
        try:
            import xlwings as xw
            self._xlwings_app = xw.apps.active
            if self._xlwings_app is None:
                # Пытаемся создать новое подключение
                self._xlwings_app = xw.apps.add()
            self._workbook = self._xlwings_app.books.active
            if self._workbook is None:
                raise ExcelConnectionError("Нет активной книги Excel")
            self._worksheet = self._workbook.sheets.active
            return True
        except Exception as e:
            raise ExcelConnectionError(f"Ошибка подключения через xlwings: {e}")
    
    def _connect_com(self) -> bool:
        """Подключается через COM API."""
        if sys.platform != 'win32':
            return False
        
        try:
            import win32com.client
            self._com_app = win32com.client.GetActiveObject("Excel.Application")
            if self._com_app is None:
                self._com_app = win32com.client.Dispatch("Excel.Application")
            self._workbook = self._com_app.ActiveWorkbook
            if self._workbook is None:
                raise ExcelConnectionError("Нет активной книги Excel")
            self._worksheet = self._workbook.ActiveSheet
            return True
        except Exception as e:
            raise ExcelConnectionError(f"Ошибка подключения через COM API: {e}")
    
    def disconnect(self):
        """Отключается от Excel."""
        self._xlwings_app = None
        self._com_app = None
        self._workbook = None
        self._worksheet = None
        self._connected = False
        self._backend = ExcelBackend.NONE
    
    def is_connected(self) -> bool:
        """Проверяет, подключен ли клиент к Excel."""
        return self._connected
    
    def get_backend(self) -> str:
        """Возвращает название используемого backend."""
        return self._backend.value
    
    def _validate_range_address(self, range_address: str) -> bool:
        """
        Валидирует адрес диапазона.
        
        Args:
            range_address: Адрес диапазона (например, "A1:B10")
            
        Returns:
            True если адрес валиден, False иначе
        """
        if not VALIDATE_RANGE_ADDRESSES:
            return True
        
        # Простая проверка формата адреса Excel
        pattern = r'^[A-Z]+[0-9]+(:[A-Z]+[0-9]+)?$'
        return bool(re.match(pattern, range_address.upper()))
    
    def _calculate_range_size(self, range_address: str) -> int:
        """
        Вычисляет размер диапазона (количество ячеек).
        
        Args:
            range_address: Адрес диапазона
            
        Returns:
            Количество ячеек в диапазоне
        """
        try:
            if ':' in range_address:
                parts = range_address.upper().split(':')
                start_col = self._column_to_number(parts[0].strip().rstrip('0123456789'))
                start_row = int(re.search(r'\d+', parts[0]).group())
                end_col = self._column_to_number(parts[1].strip().rstrip('0123456789'))
                end_row = int(re.search(r'\d+', parts[1]).group())
                return (end_row - start_row + 1) * (end_col - start_col + 1)
            else:
                return 1
        except Exception:
            return 0
    
    def _column_to_number(self, col: str) -> int:
        """Преобразует буквенное обозначение столбца в число (A=1, B=2, ...)."""
        result = 0
        for char in col:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result
    
    def get_selected_range(self) -> Optional[str]:
        """
        Получает адрес выделенного диапазона.
        
        Returns:
            Адрес диапазона в формате "A1:B10" или None если нет выделения
            
        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")
        
        try:
            if self._backend == ExcelBackend.XLWINGS:
                selection = self._xlwings_app.selection
                if selection:
                    return selection.address
                return None
            
            elif self._backend == ExcelBackend.COM:
                selection = self._com_app.Selection
                if selection:
                    return selection.Address(False, False)
                return None
        
        except Exception as e:
            raise ExcelOperationError(f"Ошибка получения выделенного диапазона: {e}")
    
    def read_range_data(self, range_address: str) -> List[List[Any]]:
        """
        Читает данные из указанного диапазона.
        
        Args:
            range_address: Адрес диапазона (например, "A1:B10")
            
        Returns:
            Двумерный список данных из диапазона
            
        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelRangeError: Если диапазон невалиден или слишком большой
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")
        
        # Валидация диапазона
        if not self._validate_range_address(range_address):
            raise ExcelRangeError(f"Невалидный адрес диапазона: {range_address}")
        
        # Проверка размера
        range_size = self._calculate_range_size(range_address)
        if range_size > MAX_RANGE_SIZE and not ALLOW_LARGE_RANGES:
            raise ExcelRangeError(
                f"Диапазон слишком большой ({range_size} ячеек). "
                f"Максимум: {MAX_RANGE_SIZE} ячеек."
            )
        
        try:
            if self._backend == ExcelBackend.XLWINGS:
                range_obj = self._worksheet.range(range_address)
                data = range_obj.value
                
                # xlwings может вернуть разные форматы в зависимости от размера
                if data is None:
                    return [[]]
                if not isinstance(data, list):
                    return [[data]]
                if len(data) > 0 and not isinstance(data[0], list):
                    return [[item] for item in data]
                return data
            
            elif self._backend == ExcelBackend.COM:
                range_obj = self._worksheet.Range(range_address)
                data = range_obj.Value
                
                # COM API может вернуть разные форматы
                if data is None:
                    return [[]]
                if not isinstance(data, (list, tuple)):
                    return [[data]]
                # Преобразуем в список списков
                if isinstance(data[0], (list, tuple)):
                    return [list(row) for row in data]
                else:
                    return [[item] for item in data]
        
        except Exception as e:
            raise ExcelOperationError(f"Ошибка чтения диапазона {range_address}: {e}")
    
    def write_formula(self, range_address: str, formula: str) -> bool:
        """
        Записывает формулу в указанный диапазон.

        Args:
            range_address: Адрес диапазона или одной ячейки
            formula: Формула Excel (без знака =, он будет добавлен автоматически)

        Returns:
            True если запись успешна

        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelRangeError: Если диапазон невалиден
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")

        # Валидация диапазона
        if not self._validate_range_address(range_address):
            raise ExcelRangeError(f"Невалидный адрес диапазона: {range_address}")

        # Нормализация формулы
        if formula.startswith('='):
            formula = formula[1:]

        try:
            if self._backend == ExcelBackend.XLWINGS:
                # Получаем текущий активный лист
                current_worksheet = self._workbook.sheets.active
                range_obj = current_worksheet.range(range_address)
                range_obj.formula = f'={formula}'
                return True

            elif self._backend == ExcelBackend.COM:
                # Получаем текущий активный лист
                current_worksheet = self._workbook.ActiveSheet
                range_obj = current_worksheet.Range(range_address)
                range_obj.Formula = f'={formula}'
                return True

        except Exception as e:
            raise ExcelOperationError(f"Ошибка записи формулы в {range_address}: {e}")

    def write_formula_to_range(self, range_address: str, formula: str) -> bool:
        """
        Записывает формулу в каждый элемент указанного диапазона.

        Args:
            range_address: Адрес диапазона (например, "A1:B10", "A:A", "1:1")
            formula: Формула Excel (без знака =, он будет добавлен автоматически)

        Returns:
            True если запись успешна

        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelRangeError: Если диапазон невалиден
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")

        # Нормализация формулы
        if formula.startswith('='):
            formula = formula[1:]

        try:
            if self._backend == ExcelBackend.XLWINGS:
                # Получаем текущий активный лист
                current_worksheet = self._workbook.sheets.active

                # Для xlwings обработка специальных диапазонов (A:A, 1:1)
                if ':' in range_address and range_address.count(':') == 1:
                    parts = range_address.split(':')

                    # Если это диапазон столбцов (например, A:A или A:Z)
                    if re.match(r'^[A-Z]+:[A-Z]+$', range_address):
                        start_col = parts[0]
                        end_col = parts[1]

                        # Получаем количество строк в используемом диапазоне
                        used_range = current_worksheet.used_range
                        if used_range:
                            max_row = used_range.last_cell.row
                        else:
                            max_row = 1048576  # Максимальное количество строк в Excel

                        # Создаем полный диапазон (например, A1:A1048576)
                        full_range = f"{start_col}1:{end_col}{max_row}"
                        range_obj = current_worksheet.range(full_range)
                        range_obj.formula = f'={formula}'
                        return True

                    # Если это диапазон строк (например, 1:1 или 1:10)
                    elif re.match(r'^\d+:\d+$', range_address):
                        start_row = parts[0]
                        end_row = parts[1]

                        # Получаем количество столбцов в используемом диапазоне
                        used_range = current_worksheet.used_range
                        if used_range:
                            max_col = self._number_to_column(used_range.last_cell.column)
                        else:
                            max_col = 'XFD'  # Максимальное количество столбцов в Excel

                        # Создаем полный диапазон (например, A1:XFD10)
                        full_range = f"A{start_row}:{max_col}{end_row}"
                        range_obj = current_worksheet.range(full_range)
                        range_obj.formula = f'={formula}'
                        return True

                # Для обычных диапазонов (например, A1:B10)
                range_obj = current_worksheet.range(range_address)
                range_obj.formula = f'={formula}'
                return True

            elif self._backend == ExcelBackend.COM:
                # Получаем текущий активный лист
                current_worksheet = self._workbook.ActiveSheet

                # Для COM API обработка специальных диапазонов (A:A, 1:1)
                if ':' in range_address and range_address.count(':') == 1:
                    parts = range_address.split(':')

                    # Если это диапазон столбцов (например, A:A или A:Z)
                    if re.match(r'^[A-Z]+:[A-Z]+$', range_address):
                        start_col = parts[0]
                        end_col = parts[1]

                        # Получаем количество строк в используемом диапазоне
                        used_range = current_worksheet.UsedRange
                        if used_range:
                            max_row = used_range.Rows.Count
                        else:
                            max_row = 1048576  # Максимальное количество строк в Excel

                        # Создаем полный диапазон (например, A1:A1048576)
                        full_range = f"{start_col}1:{end_col}{max_row}"
                        range_obj = current_worksheet.Range(full_range)
                        range_obj.Formula = f'={formula}'
                        return True

                    # Если это диапазон строк (например, 1:1 или 1:10)
                    elif re.match(r'^\d+:\d+$', range_address):
                        start_row = parts[0]
                        end_row = parts[1]

                        # Получаем количество столбцов в используемом диапазоне
                        used_range = current_worksheet.UsedRange
                        if used_range:
                            max_col = self._number_to_column(used_range.Columns.Count)
                        else:
                            max_col = 'XFD'  # Максимальное количество столбцов в Excel

                        # Создаем полный диапазон (например, A1:XFD10)
                        full_range = f"A{start_row}:{max_col}{end_row}"
                        range_obj = current_worksheet.Range(full_range)
                        range_obj.Formula = f'={formula}'
                        return True

                # Для обычных диапазонов (например, A1:B10)
                range_obj = current_worksheet.Range(range_address)
                range_obj.Formula = f'={formula}'
                return True

        except Exception as e:
            raise ExcelOperationError(f"Ошибка записи формулы в диапазон {range_address}: {e}")

    def get_workbook_info(self) -> Dict[str, Any]:
        """
        Получает информацию о текущей книге и листах.
        
        Returns:
            Словарь с информацией о книге:
            - name: имя книги
            - path: путь к файлу
            - sheets: список имен листов
            - active_sheet: имя активного листа
            
        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")
        
        try:
            if self._backend == ExcelBackend.XLWINGS:
                return {
                    'name': self._workbook.name,
                    'path': self._workbook.fullname,
                    'sheets': [sheet.name for sheet in self._workbook.sheets],
                    'active_sheet': self._worksheet.name,
                }
            
            elif self._backend == ExcelBackend.COM:
                return {
                    'name': self._workbook.Name,
                    'path': self._workbook.FullName,
                    'sheets': [sheet.Name for sheet in self._workbook.Worksheets],
                    'active_sheet': self._worksheet.Name,
                }
        
        except Exception as e:
            raise ExcelOperationError(f"Ошибка получения информации о книге: {e}")
    
    def detect_data_structure(self, start_range: Optional[str] = None) -> Dict[str, Any]:
        """
        Анализирует структуру данных на листе.
        
        Определяет заголовки, типы данных и активную область данных.
        
        Args:
            start_range: Начальный диапазон для анализа (опционально)
                        Если не указан, используется используемый диапазон листа
        
        Returns:
            Словарь с информацией о структуре:
            - headers: список заголовков
            - header_row: номер строки с заголовками
            - data_start_row: первая строка с данными
            - columns: информация о столбцах (типы, имена)
            - used_range: адрес используемого диапазона
            
        Raises:
            ExcelConnectionError: Если не подключен к Excel
            ExcelOperationError: Если операция не удалась
        """
        if not self._connected:
            raise ExcelConnectionError("Не подключен к Excel. Вызовите connect() сначала.")
        
        try:
            # Получаем используемый диапазон
            if start_range is None:
                used_range = self._get_used_range()
            else:
                used_range = start_range
            
            if not used_range:
                return {
                    'headers': [],
                    'header_row': None,
                    'data_start_row': None,
                    'columns': [],
                    'used_range': None,
                }
            
            # Определяем границы диапазона
            if ':' in used_range:
                parts = used_range.split(':')
                start_cell = parts[0]
                end_cell = parts[1]
            else:
                start_cell = used_range
                end_cell = used_range
            
            # Извлекаем номера строк
            start_row = int(re.search(r'\d+', start_cell).group())
            end_row = int(re.search(r'\d+', end_cell).group())
            start_col = start_cell.rstrip('0123456789')
            end_col = end_cell.rstrip('0123456789')
            
            # Определяем заголовки
            headers = []
            header_row = None
            
            if AUTO_DETECT_HEADERS:
                # Ищем заголовки в первых строках
                for row_num in range(MIN_HEADER_ROW, min(MAX_HEADER_ROW + 1, start_row + 3)):
                    row_range = f"{start_col}{row_num}:{end_col}{row_num}"
                    row_data = self.read_range_data(row_range)
                    if row_data and len(row_data) > 0:
                        row_values = row_data[0] if isinstance(row_data[0], list) else row_data
                        # Проверяем, похожи ли значения на заголовки (строки, не пустые)
                        if all(isinstance(v, str) or v is None for v in row_values):
                            headers = [str(v) if v is not None else "" for v in row_values]
                            header_row = row_num
                            break
            
            # Если заголовки не найдены, используем первую строку
            if not headers:
                row_range = f"{start_col}{start_row}:{end_col}{start_row}"
                row_data = self.read_range_data(row_range)
                if row_data and len(row_data) > 0:
                    row_values = row_data[0] if isinstance(row_data[0], list) else row_data
                    headers = [str(v) if v is not None else f"Column{i+1}" for i, v in enumerate(row_values)]
                    header_row = start_row
            
            data_start_row = (header_row or start_row) + 1
            
            # Анализ столбцов (если есть данные)
            columns = []
            if data_start_row <= end_row and headers:
                for col_idx, header in enumerate(headers):
                    col_letter = self._number_to_column(self._column_to_number(start_col) + col_idx)
                    # Читаем несколько значений для определения типа
                    sample_range = f"{col_letter}{data_start_row}:{col_letter}{min(data_start_row + 10, end_row)}"
                    try:
                        sample_data = self.read_range_data(sample_range)
                        sample_values = [row[0] if isinstance(row, list) and len(row) > 0 else None for row in sample_data]
                        
                        # Определяем тип данных
                        data_type = "unknown"
                        if all(isinstance(v, (int, float)) or v is None for v in sample_values if v is not None):
                            data_type = "numeric"
                        elif all(isinstance(v, str) or v is None for v in sample_values if v is not None):
                            data_type = "text"
                        
                        columns.append({
                            'name': header,
                            'column': col_letter,
                            'type': data_type,
                        })
                    except Exception:
                        columns.append({
                            'name': header,
                            'column': col_letter,
                            'type': "unknown",
                        })
            
            return {
                'headers': headers,
                'header_row': header_row,
                'data_start_row': data_start_row,
                'columns': columns,
                'used_range': used_range,
            }
        
        except Exception as e:
            raise ExcelOperationError(f"Ошибка анализа структуры данных: {e}")
    
    def _get_used_range(self) -> Optional[str]:
        """Получает адрес используемого диапазона листа."""
        try:
            if self._backend == ExcelBackend.XLWINGS:
                used_range = self._worksheet.used_range
                if used_range:
                    return used_range.address
                return None
            
            elif self._backend == ExcelBackend.COM:
                used_range = self._worksheet.UsedRange
                if used_range:
                    return used_range.Address(False, False)
                return None
        except Exception:
            return None
    
    def _number_to_column(self, num: int) -> str:
        """Преобразует число в буквенное обозначение столбца (1=A, 2=B, ...)."""
        result = ""
        while num > 0:
            num -= 1
            result = chr(65 + (num % 26)) + result
            num //= 26
        return result

